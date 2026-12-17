package com.tx.template.excel;

import com.tx.template.All7;
import com.tx.template.exception.MissingTemplateDataException;
import com.tx.template.exception.TemplateException;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Test;

import java.math.BigDecimal;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.Optional;
import java.util.stream.Stream;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Records, JavaBeans, ResultSets and streams as template data, with the All7 report's names. */
class ExcelTemplateObjectDataTest {

    record Account(String name) {
    }

    record Company(String COMPANY_CD, Account account) {
    }

    record Run(String YTD_THROUGH, Company company, List<Premium> dwp, Optional<String> ACCOUNT_NAME) {
    }

    /** A JavaBean with getters, a boolean {@code is} getter and a public field. */
    public static final class Premium {
        public String COMPANY_CD;
        private final BigDecimal writtenPremium;
        private final boolean snapshot;

        Premium(String company, String writtenPremium, boolean snapshot) {
            this.COMPANY_CD = company;
            this.writtenPremium = new BigDecimal(writtenPremium);
            this.snapshot = snapshot;
        }

        public BigDecimal getWRITTEN_PREMIUM() {
            return writtenPremium;
        }

        public boolean isSNAPSHOT() {
            return snapshot;
        }
    }

    @Test
    void recordRootWithNestedRecordsBeansAndOptional() throws Exception {
        Run run = new Run("10/2026", new Company("ALL", new Account("QuickSolver")),
                List.of(new Premium("01", "150000.50", false), new Premium("02", "80000.00", true)),
                Optional.of("QuickSolver All7"));
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{YTD_THROUGH}}", "{{company.COMPANY_CD}}", "{{Company.Account.Name}}", "{{ACCOUNT_NAME}}"},
                new String[] {"{{dwp.COMPANY_CD}}", "{{dwp.WRITTEN_PREMIUM}}", "{{dwp.SNAPSHOT}}"},
                new String[] {"end"}), run)) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals("YTD Through: 10/2026", sheet.getRow(3).getCell(0).getStringCellValue(), "the heading");
            assertEquals(List.of("10/2026", "ALL", "QuickSolver", "QuickSolver All7"), texts(sheet.getRow(6), 4));
            assertEquals("01", sheet.getRow(7).getCell(0).getStringCellValue());
            assertEquals(150000.5, sheet.getRow(7).getCell(1).getNumericCellValue());
            assertEquals(false, sheet.getRow(7).getCell(2).getBooleanCellValue());
            assertEquals(true, sheet.getRow(8).getCell(2).getBooleanCellValue());
            assertEquals("end", sheet.getRow(9).getCell(0).getStringCellValue());
        }
    }

    @Test
    void resultSetRowsFillATableByColumnLabel() throws Exception {
        try (Connection db = DriverManager.getConnection("jdbc:h2:mem:all7-premium;DB_CLOSE_DELAY=-1");
             Statement sql = db.createStatement()) {
            sql.execute("CREATE TABLE premium(company_cd VARCHAR(2), premium_month DATE, standard_premium DECIMAL(12,2), "
                    + "dia_rate DECIMAL(5,2), surcharge_desc CLOB, surcharge_doc BLOB)");
            sql.execute("INSERT INTO premium VALUES ('01', DATE '2026-10-01', 150000.50, 2.36, 'Late filing surcharge', X'01'), "
                    + "('02', NULL, NULL, NULL, NULL, NULL)");
            try (ResultSet dwp = sql.executeQuery("SELECT company_cd, standard_premium AS written_premium, dia_rate, "
                    + "surcharge_desc, surcharge_doc FROM premium ORDER BY company_cd")) {
                try (Workbook out = All7.render(All7.listRows(
                        new String[] {"{{#if dwp}}"},
                        new String[] {"Premiums"},
                        new String[] {"{{/if}}"},
                        new String[] {"{{dwp.company_cd}}", "{{dwp.WRITTEN_PREMIUM}}", "{{dwp.DIA_RATE}}",
                                "{{dwp.SURCHARGE_DESC}}", "{{dwp.surcharge_doc}}"}),
                        withDwp(dwp), ExcelTemplateOptions.defaults().strict(true))) {
                    Sheet sheet = out.getSheetAt(0);
                    assertEquals("Premiums", sheet.getRow(6).getCell(0).getStringCellValue());
                    Row first = sheet.getRow(7);
                    assertEquals("01", first.getCell(0).getStringCellValue());
                    assertEquals(150000.5, first.getCell(1).getNumericCellValue());
                    assertEquals(2.36, first.getCell(2).getNumericCellValue());
                    assertEquals("Late filing surcharge", first.getCell(3).getStringCellValue());
                    assertEquals(CellType.BLANK, first.getCell(4).getCellType());
                    Row second = sheet.getRow(8);
                    assertEquals("02", second.getCell(0).getStringCellValue());
                    assertEquals(CellType.BLANK, second.getCell(1).getCellType());
                }
            }
        }
    }

    @Test
    void strictModeReportsAColumnTheQueryDidNotSelect() throws Exception {
        try (Connection db = DriverManager.getConnection("jdbc:h2:mem:all7-strict");
             Statement sql = db.createStatement()) {
            ResultSet dwp = sql.executeQuery("SELECT '01' AS company_cd");
            MissingTemplateDataException error = assertThrows(MissingTemplateDataException.class, () -> All7.render(
                    All7.listRows(new String[] {"{{dwp.COMPANY_CD}}", "{{dwp.WRITTEN_PREMIUM}}"}),
                    withDwp(dwp), ExcelTemplateOptions.defaults().strict(true)));
            assertEquals(Map.of("dwp.WRITTEN_PREMIUM", All7.SHEET + "!B7"), error.missing());
        }
    }

    @Test
    void oneShotStreamIsReadOnceAndUsedEverywhere() throws Exception {
        Stream<Map<String, Object>> dwp = All7.dwp().stream();
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{#if dwp}}"},
                new String[] {"Premiums"},
                new String[] {"{{/if}}"},
                new String[] {"{{#each dwp}}"},
                new String[] {"{{COMPANY_CD}}"},
                new String[] {"{{/each}}"},
                new String[] {"{{#each COMPANIES}}"},
                new String[] {"{{COMPANIES}}"},
                new String[] {"{{/each}}"}), Map.of("dwp", dwp, "COMPANIES", new int[] {1, 2}))) {
            Sheet sheet = out.getSheetAt(0);
            List<Object> column = new ArrayList<>();
            for (int r = All7.FIRST_LIST_ROW; r <= sheet.getLastRowNum(); r++) {
                var cell = sheet.getRow(r).getCell(0);
                column.add(cell.getCellType() == CellType.NUMERIC ? cell.getNumericCellValue() : cell.getStringCellValue());
            }
            assertEquals(List.of("Premiums", "01", "02", 1.0, 2.0), column);
        }
    }

    @Test
    void rootThatIsNotAnObjectWithFieldsIsRejected() {
        TemplateException error = assertThrows(TemplateException.class, () -> All7.render(All7.workbook(), "10/2026"));
        assertTrue(error.getMessage().contains("java.lang.String"), error.getMessage());
    }

    public static final class Broken {
        public String getYTD_THROUGH() {
            throw new IllegalStateException("lazy load failed");
        }
    }

    @Test
    void failingGetterNamesThePropertyAndCause() {
        TemplateException error = assertThrows(TemplateException.class, () -> All7.render(All7.workbook(), new Broken()));
        assertTrue(error.getMessage().contains("YTD_THROUGH") && error.getMessage().contains("lazy load failed"),
                error.getMessage());
    }

    @Test
    void bigDecimalFromAPojoKeepsItsValue() throws Exception {
        record Totals(BigDecimal WRITTEN_PREMIUM) {
        }
        try (Workbook out = All7.render(All7.listRows(new String[] {"{{WRITTEN_PREMIUM}}"}),
                new Totals(new BigDecimal("230000.50")))) {
            assertEquals(230000.5, out.getSheetAt(0).getRow(6).getCell(0).getNumericCellValue());
        }
    }

    /** The report's data with the premiums from a query. */
    private static Map<String, Object> withDwp(ResultSet dwp) {
        Map<String, Object> data = All7.data();
        data.put("dwp", dwp);
        return data;
    }

    private static List<String> texts(Row row, int cells) {
        List<String> values = new ArrayList<>();
        for (int c = 0; c < cells; c++) {
            values.add(row.getCell(c).getStringCellValue());
        }
        return values;
    }
}
