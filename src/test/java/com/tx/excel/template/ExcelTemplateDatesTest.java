package com.tx.excel.template;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.Statement;
import java.time.Instant;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.time.OffsetDateTime;
import java.time.ZoneId;
import java.time.ZoneOffset;
import java.time.ZonedDateTime;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Date and time values become real Excel dates, in a chosen zone, readable without a template format. */
class ExcelTemplateDatesTest {

    private static final LocalDateTime AT = LocalDateTime.of(2026, 3, 1, 14, 30);
    private static final ExcelTemplateOptions UTC = ExcelTemplateOptions.defaults().zone(ZoneOffset.UTC);

    @Test
    void everyDateTypeInAGeneralCellBecomesAFormattedDate() throws Exception {
        Map<String, Object> data = new HashMap<>();
        data.put("localDate", AT.toLocalDate());
        data.put("localDateTime", AT);
        data.put("localTime", LocalTime.of(14, 30));
        data.put("instant", AT.toInstant(ZoneOffset.UTC));
        data.put("offset", OffsetDateTime.of(AT.plusHours(5).plusMinutes(30), ZoneOffset.ofHoursMinutes(5, 30)));
        data.put("zoned", ZonedDateTime.of(AT, ZoneOffset.UTC).withZoneSameInstant(ZoneId.of("America/New_York")));
        data.put("utilDate", java.util.Date.from(AT.toInstant(ZoneOffset.UTC)));
        data.put("sqlDate", java.sql.Date.valueOf(AT.toLocalDate()));
        data.put("timestamp", java.sql.Timestamp.valueOf(AT));
        data.put("sqlTime", java.sql.Time.valueOf(LocalTime.of(14, 30)));
        List<String> keys = new ArrayList<>(List.of("localDate", "localDateTime", "localTime", "instant", "offset",
                "zoned", "utilDate", "sqlDate", "timestamp", "sqlTime"));

        try (Workbook out = render(template(placeholders(keys)), data, UTC)) {
            Row row = out.getSheetAt(0).getRow(0);
            double day = DateUtil.getExcelDate(AT.toLocalDate());
            double dateTime = DateUtil.getExcelDate(AT);
            double time = (14 * 60 + 30) / 1440d;
            double[] expected = {day, dateTime, time, dateTime, dateTime, dateTime, dateTime, day, dateTime, time};
            String[] formats = {"m/d/yy", "m/d/yy h:mm", "h:mm:ss"};
            int[] kind = {0, 1, 2, 1, 1, 1, 1, 0, 1, 2};
            for (int i = 0; i < keys.size(); i++) {
                Cell cell = row.getCell(i);
                assertEquals(expected[i], cell.getNumericCellValue(), 1e-9, keys.get(i));
                assertEquals(formats[kind[i]], cell.getCellStyle().getDataFormatString(), keys.get(i));
            }
        }
    }

    @Test
    void instantsFollowTheChosenZoneAndDatabaseTimestampsDoNot() throws Exception {
        Instant noonUtc = LocalDateTime.of(2026, 3, 1, 12, 0).toInstant(ZoneOffset.UTC);
        try (Connection db = DriverManager.getConnection("jdbc:h2:mem:dates");
             Statement sql = db.createStatement()) {
            ResultSet rows = sql.executeQuery("SELECT TIMESTAMP '2026-03-01 14:30:00' AS placed");
            ExcelTemplateOptions kolkata = ExcelTemplateOptions.defaults().zone(ZoneId.of("Asia/Kolkata"));
            try (Workbook out = render(template(new String[] {"{{instant}}", "{{rows.placed}}"}),
                    Map.of("instant", noonUtc, "rows", rows), kolkata)) {
                Row row = out.getSheetAt(0).getRow(0);
                assertEquals(DateUtil.getExcelDate(LocalDateTime.of(2026, 3, 1, 17, 30)),
                        row.getCell(0).getNumericCellValue(), 1e-9);
                assertEquals(DateUtil.getExcelDate(AT), row.getCell(1).getNumericCellValue(), 1e-9);
            }
        }
    }

    @Test
    void datesAsTextInlineInTextCellsAndWithCustomFormats() throws Exception {
        XSSFWorkbook template = template(new String[] {"Due: {{due}}", "{{at}}", "{{at}}"});
        CellStyle text = template.createCellStyle();
        text.setDataFormat(template.createDataFormat().getFormat("@"));
        template.getSheetAt(0).getRow(0).getCell(1).setCellStyle(text);
        Map<String, Object> data = Map.of("due", AT.toLocalDate(), "at", AT);
        try (Workbook out = render(template, data, UTC)) {
            Row row = out.getSheetAt(0).getRow(0);
            assertEquals("Due: 2026-03-01", row.getCell(0).getStringCellValue());
            assertEquals("2026-03-01 14:30:00", row.getCell(1).getStringCellValue());
        }
        ExcelTemplateOptions custom = UTC.dateTimeFormat("dd-mmm-yyyy hh:mm").textFormats(
                DateTimeFormatter.ofPattern("dd/MM/yyyy"), DateTimeFormatter.ofPattern("dd/MM/yyyy HH:mm"),
                DateTimeFormatter.ofPattern("HH:mm"));
        try (Workbook out = render(template(new String[] {"Due: {{due}}", "{{at}}"}), data, custom)) {
            Row row = out.getSheetAt(0).getRow(0);
            assertEquals("Due: 01/03/2026", row.getCell(0).getStringCellValue());
            assertEquals("dd-mmm-yyyy hh:mm", row.getCell(1).getCellStyle().getDataFormatString());
        }
    }

    @Test
    void dateFormattedCellAcceptsIsoTextAndKeepsItsOwnFormat() throws Exception {
        XSSFWorkbook template = template(new String[] {"{{a}}", "{{b}}", "{{c}}", "{{d}}"});
        CellStyle dated = template.createCellStyle();
        dated.setDataFormat(template.createDataFormat().getFormat("dd-mmm-yyyy"));
        for (Cell cell : template.getSheetAt(0).getRow(0)) {
            cell.setCellStyle(dated);
        }
        try (Workbook out = render(template, Map.of("a", "2026-03-01", "b", "2026-03-01 14:30",
                "c", AT, "d", "not a date"), UTC)) {
            Row row = out.getSheetAt(0).getRow(0);
            assertEquals(DateUtil.getExcelDate(AT.toLocalDate()), row.getCell(0).getNumericCellValue(), 1e-9);
            assertEquals(DateUtil.getExcelDate(AT), row.getCell(1).getNumericCellValue(), 1e-9);
            assertEquals("dd-mmm-yyyy", row.getCell(2).getCellStyle().getDataFormatString());
            assertEquals("not a date", row.getCell(3).getStringCellValue());
        }
    }

    @Test
    void aColumnOfDatesAddsOneStyleNotOnePerRow() throws Exception {
        XSSFWorkbook template = template(new String[] {"{{rows.day}}"});
        int stylesBefore = template.getNumCellStyles();
        List<Map<String, Object>> rows = new ArrayList<>();
        for (int i = 0; i < 200; i++) {
            rows.add(Map.of("day", AT.toLocalDate().plusDays(i)));
        }
        try (Workbook out = render(template, Map.of("rows", rows), UTC)) {
            assertEquals(stylesBefore + 1, out.getNumCellStyles());
            assertEquals(DateUtil.getExcelDate(AT.toLocalDate().plusDays(199)),
                    out.getSheetAt(0).getRow(199).getCell(0).getNumericCellValue(), 1e-9);
        }
    }

    @Test
    void datesInFormulasBeforeExcelsFirstDateAndIn1904Workbooks() throws Exception {
        XSSFWorkbook template = template(new String[] {"{{old}}", "{{day}}"});
        ((XSSFCell) template.getSheetAt(0).getRow(0).createCell(2)).getCTCell().addNewF().setStringValue("{{day}}+30");
        Map<String, Object> data = Map.of("old", LocalDate.of(1850, 6, 1), "day", AT.toLocalDate());
        try (Workbook out = render(template, data, UTC)) {
            Row row = out.getSheetAt(0).getRow(0);
            assertEquals("1850-06-01", row.getCell(0).getStringCellValue());
            assertEquals(CellType.FORMULA, row.getCell(2).getCellType());
            assertEquals((long) DateUtil.getExcelDate(AT.toLocalDate()) + "+30", row.getCell(2).getCellFormula());
        }
        XSSFWorkbook mac = template(new String[] {"{{day}}"});
        var settings = mac.getCTWorkbook().isSetWorkbookPr() ? mac.getCTWorkbook().getWorkbookPr()
                : mac.getCTWorkbook().addNewWorkbookPr();
        settings.setDate1904(true);
        assertTrue(mac.isDate1904());
        try (Workbook out = render(mac, data, UTC)) {
            assertEquals(DateUtil.getExcelDate(AT.toLocalDate(), true),
                    out.getSheetAt(0).getRow(0).getCell(0).getNumericCellValue(), 1e-9);
            assertTrue(DateUtil.getExcelDate(AT.toLocalDate(), true) < DateUtil.getExcelDate(AT.toLocalDate()));
        }
    }

    private static String[] placeholders(List<String> keys) {
        return keys.stream().map(key -> "{{" + key + "}}").toArray(String[]::new);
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

    private static Workbook render(XSSFWorkbook template, Object data, ExcelTemplateOptions options) throws Exception {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        template.write(bytes);
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(bytes.toByteArray()), data, options);
        return WorkbookFactory.create(new ByteArrayInputStream(rendered));
    }
}
