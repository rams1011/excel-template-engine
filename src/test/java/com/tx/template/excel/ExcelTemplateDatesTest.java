package com.tx.template.excel;

import com.tx.template.All7;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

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
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.row;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Date and time values become real Excel dates, in a chosen zone, readable without a template format. */
class ExcelTemplateDatesTest {

    private static final LocalDateTime AT = LocalDateTime.of(2026, 3, 1, 14, 30);
    private static final ExcelTemplateOptions UTC = ExcelTemplateOptions.defaults().zone(ZoneOffset.UTC);

    /** The premium month as each kind of Java date a database or API may give. */
    @Test
    void everyDateTypeInAGeneralCellBecomesAFormattedDate() throws Exception {
        List<Object> months = List.of(AT.toLocalDate(), AT, LocalTime.of(14, 30), AT.toInstant(ZoneOffset.UTC),
                OffsetDateTime.of(AT.plusHours(5).plusMinutes(30), ZoneOffset.ofHoursMinutes(5, 30)),
                ZonedDateTime.of(AT, ZoneOffset.UTC).withZoneSameInstant(ZoneId.of("America/New_York")),
                java.util.Date.from(AT.toInstant(ZoneOffset.UTC)), java.sql.Date.valueOf(AT.toLocalDate()),
                java.sql.Timestamp.valueOf(AT), java.sql.Time.valueOf(LocalTime.of(14, 30)));
        List<Map<String, Object>> dwp = new ArrayList<>();
        for (Object month : months) {
            dwp.add(row("PREMIUM_MONTH", month));
        }
        Map<String, Object> data = All7.data();
        data.put("dwp", dwp);

        try (Workbook out = All7.render(All7.listRows(new String[] {"{{dwp.PREMIUM_MONTH}}"}), data, UTC)) {
            Sheet sheet = out.getSheetAt(0);
            double day = DateUtil.getExcelDate(AT.toLocalDate());
            double dateTime = DateUtil.getExcelDate(AT);
            double time = (14 * 60 + 30) / 1440d;
            double[] expected = {day, dateTime, time, dateTime, dateTime, dateTime, dateTime, day, dateTime, time};
            String[] formats = {"m/d/yy", "m/d/yy h:mm", "h:mm:ss"};
            int[] kind = {0, 1, 2, 1, 1, 1, 1, 0, 1, 2};
            for (int i = 0; i < months.size(); i++) {
                Cell cell = sheet.getRow(All7.FIRST_LIST_ROW + i).getCell(0);
                String type = months.get(i).getClass().getSimpleName();
                assertEquals(expected[i], cell.getNumericCellValue(), 1e-9, type);
                assertEquals(formats[kind[i]], cell.getCellStyle().getDataFormatString(), type);
            }
        }
    }

    @Test
    void instantsFollowTheChosenZoneAndDatabaseTimestampsDoNot() throws Exception {
        Instant noonUtc = LocalDateTime.of(2026, 3, 1, 12, 0).toInstant(ZoneOffset.UTC);
        try (Connection db = DriverManager.getConnection("jdbc:h2:mem:all7-dates");
             Statement sql = db.createStatement()) {
            ResultSet dwp = sql.executeQuery("SELECT TIMESTAMP '2026-03-01 14:30:00' AS premium_month");
            ExcelTemplateOptions kolkata = ExcelTemplateOptions.defaults().zone(ZoneId.of("Asia/Kolkata"));
            Map<String, Object> data = All7.data();
            data.put("RUN_TIMESTAMP", noonUtc);
            data.put("dwp", dwp);
            try (Workbook out = All7.render(All7.listRows(new String[] {"{{RUN_TIMESTAMP}}", "{{dwp.PREMIUM_MONTH}}"}),
                    data, kolkata)) {
                Row row = out.getSheetAt(0).getRow(6);
                assertEquals(DateUtil.getExcelDate(LocalDateTime.of(2026, 3, 1, 17, 30)),
                        row.getCell(0).getNumericCellValue(), 1e-9);
                assertEquals(DateUtil.getExcelDate(AT), row.getCell(1).getNumericCellValue(), 1e-9);
            }
        }
    }

    /** The template's own "Run Date: {{RUN_TIMESTAMP}}" and "YTD Through: {{YTD_THROUGH}}" are dates inside text. */
    @Test
    void datesAsTextInlineInTextCellsAndWithCustomFormats() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("RUN_TIMESTAMP", AT);
        data.put("YTD_THROUGH", AT.toLocalDate());
        XSSFWorkbook template = All7.workbook("B3", "{{RUN_TIMESTAMP}}", "C3", "{{RUN_TIMESTAMP}}");
        CellStyle text = template.createCellStyle();
        text.setDataFormat(template.createDataFormat().getFormat("@"));
        template.getSheetAt(0).getRow(2).getCell(2).setCellStyle(text);
        try (Workbook out = All7.render(template, data, UTC)) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("Run Date: 2026-03-01 14:30:00", sheet.getRow(2).getCell(0).getStringCellValue());
            assertEquals("YTD Through: 2026-03-01", sheet.getRow(3).getCell(0).getStringCellValue());
            assertEquals("2026-03-01 14:30:00", sheet.getRow(2).getCell(2).getStringCellValue(), "a text cell");
        }
        ExcelTemplateOptions custom = UTC.dateTimeFormat("dd-mmm-yyyy hh:mm").textFormats(
                DateTimeFormatter.ofPattern("dd/MM/yyyy"), DateTimeFormatter.ofPattern("dd/MM/yyyy HH:mm"),
                DateTimeFormatter.ofPattern("HH:mm"));
        try (Workbook out = All7.render(All7.workbook("B3", "{{RUN_TIMESTAMP}}"), data, custom)) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("Run Date: 01/03/2026 14:30", sheet.getRow(2).getCell(0).getStringCellValue());
            assertEquals("YTD Through: 01/03/2026", sheet.getRow(3).getCell(0).getStringCellValue());
            assertEquals("dd-mmm-yyyy hh:mm", sheet.getRow(2).getCell(1).getCellStyle().getDataFormatString());
        }
    }

    @Test
    void dateFormattedCellAcceptsIsoTextAndKeepsItsOwnFormat() throws Exception {
        XSSFWorkbook template = All7.listRows(new String[] {"{{YTD_START}}", "{{RUN_TIMESTAMP}}", "{{YTD_END}}", "{{YTD_THROUGH}}"});
        CellStyle dated = template.createCellStyle();
        dated.setDataFormat(template.createDataFormat().getFormat("dd-mmm-yyyy"));
        for (Cell cell : template.getSheetAt(0).getRow(6)) {
            cell.setCellStyle(dated);
        }
        Map<String, Object> data = All7.data();
        data.putAll(Map.of("YTD_START", "2026-03-01", "RUN_TIMESTAMP", "2026-03-01 14:30", "YTD_END", AT,
                "YTD_THROUGH", "not a date"));
        try (Workbook out = All7.render(template, data, UTC)) {
            Row row = out.getSheetAt(0).getRow(6);
            assertEquals(DateUtil.getExcelDate(AT.toLocalDate()), row.getCell(0).getNumericCellValue(), 1e-9);
            assertEquals(DateUtil.getExcelDate(AT), row.getCell(1).getNumericCellValue(), 1e-9);
            assertEquals("dd-mmm-yyyy", row.getCell(2).getCellStyle().getDataFormatString());
            assertEquals("not a date", row.getCell(3).getStringCellValue());
        }
    }

    @Test
    void aColumnOfDatesAddsOneStyleNotOnePerRow() throws Exception {
        XSSFWorkbook template = All7.listRows(new String[] {"{{dwp.PREMIUM_MONTH}}"});
        int stylesBefore = template.getNumCellStyles();
        List<Map<String, Object>> dwp = new ArrayList<>();
        for (int i = 0; i < 200; i++) {
            dwp.add(row("PREMIUM_MONTH", AT.toLocalDate().plusDays(i)));
        }
        Map<String, Object> data = All7.data();
        data.put("dwp", dwp);
        try (Workbook out = All7.render(template, data, UTC)) {
            assertEquals(stylesBefore + 1, out.getNumCellStyles());
            assertEquals(DateUtil.getExcelDate(AT.toLocalDate().plusDays(199)),
                    out.getSheetAt(0).getRow(All7.FIRST_LIST_ROW + 199).getCell(0).getNumericCellValue(), 1e-9);
        }
    }

    @Test
    void datesInFormulasBeforeExcelsFirstDateAndIn1904Workbooks() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("YTD_START", LocalDate.of(1850, 6, 1));
        data.put("YTD_END", AT.toLocalDate());
        try (Workbook out = All7.render(All7.listRows(new String[] {"{{YTD_START}}", "{{YTD_END}}", "={{YTD_END}}+30"}),
                data, UTC)) {
            Row row = out.getSheetAt(0).getRow(6);
            assertEquals("1850-06-01", row.getCell(0).getStringCellValue());
            assertEquals(CellType.FORMULA, row.getCell(2).getCellType());
            assertEquals((long) DateUtil.getExcelDate(AT.toLocalDate()) + "+30", row.getCell(2).getCellFormula());
        }
        XSSFWorkbook mac = All7.listRows(new String[] {"{{YTD_END}}"});
        var settings = mac.getCTWorkbook().isSetWorkbookPr() ? mac.getCTWorkbook().getWorkbookPr()
                : mac.getCTWorkbook().addNewWorkbookPr();
        settings.setDate1904(true);
        assertTrue(mac.isDate1904());
        try (Workbook out = All7.render(mac, data, UTC)) {
            assertEquals(DateUtil.getExcelDate(AT.toLocalDate(), true),
                    out.getSheetAt(0).getRow(6).getCell(0).getNumericCellValue(), 1e-9);
            assertTrue(DateUtil.getExcelDate(AT.toLocalDate(), true) < DateUtil.getExcelDate(AT.toLocalDate()));
        }
    }
}
