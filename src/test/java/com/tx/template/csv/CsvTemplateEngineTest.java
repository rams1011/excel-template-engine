package com.tx.template.csv;

import com.tx.template.All7;
import com.tx.template.exception.MissingTemplateDataException;
import com.tx.template.exception.TemplateException;
import com.tx.template.exception.TemplateSyntaxException;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.math.BigDecimal;
import java.nio.charset.Charset;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.OffsetDateTime;
import java.time.ZoneOffset;
import java.time.format.DateTimeFormatter;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.row;
import static com.tx.template.All7.surcharge;
import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

/** Fills CSV templates: the QuickSolver All7 YTD report's, and small ones with its data. */
class CsvTemplateEngineTest {

    private static final CsvTemplateOptions LF = CsvTemplateOptions.defaults().lineSeparator("\n");
    private static final String ALL7_CSV = """
            H,QUICKSOLVER_ALL7,20260101,20261031,20261101020304
            Record,Company,Written premium,DIA rate
            D,01,150000.50,2.36
            D,02,80000.00,2.38
            T,2,230000.50,
            """;

    private final Map<String, Object> data = All7.data();

    @Test
    void theReportsTemplateFillsTheHeadingTheCompaniesAndTheTrailer() {
        assertEquals(ALL7_CSV, fill(All7.csvTemplate(), LF));
        assertEquals(ALL7_CSV.replace("\n", "\r\n"), fill(All7.csvTemplate(), CsvTemplateOptions.defaults()));
    }

    @Test
    void withoutPremiumsTheReportHasItsHeadingAndTrailerOnly() {
        data.put("dwp", List.of());
        data.put("totals", row("COMPANIES", 0L, "WRITTEN_PREMIUM", null));
        assertEquals("""
                H,QUICKSOLVER_ALL7,20260101,20261031,20261101020304
                Record,Company,Written premium,DIA rate
                T,0,,
                """, fill(All7.csvTemplate(), LF));
    }

    @Test
    void valuesAreQuotedWhenTheyNeedIt() {
        data.put("surcharge", List.of(surcharge("01", "1011.00", "Late filing, 2nd notice"),
                surcharge("02", "-1500.25", "Say \"Hi\" surcharge")));
        assertEquals("""
                S,01,"Late filing, 2nd notice",1011.00
                S,02,"Say ""Hi"" surcharge",-1500.25
                T,"230,000.50"
                """, fill("""
                {{#each surcharge}}
                S,{{CO_CODE}},{{SURCHARGE_TEXT}},{{SURCHARGE_AMT:0.00}}
                {{/each}}
                T,{{totals.WRITTEN_PREMIUM:#,##0.00}}
                """, LF));
    }

    @Test
    void textMayStandAroundPlaceholders() {
        data.put("NOTHING", null);
        assertEquals("""
                Through: 10/31/2026,2026-2026
                "Total: 230,000.50 USD","Year 2026",Note:\s
                Company 01,D
                Company 02,D
                """, fill("""
                Through: {{YTD_END:MM/dd/yyyy}},{{REPORT_YEAR}}-{{REPORT_YEAR}}
                Total: {{totals.WRITTEN_PREMIUM:#,##0.00}} USD,"Year {{REPORT_YEAR}}",Note: {{NOTHING}}
                Company {{dwp.COMPANY_CD}},D
                """, LF));
    }

    @Test
    void aNumberFormatMayStartWithADollarSign() {
        data.put("PREMIUM", new BigDecimal("276528"));
        data.put("LOSS", new BigDecimal("-1500.255"));
        data.put("NOTHING", null);
        assertEquals("$276528.00,\"$276,528.00\",\"-$1,500.26\",,Total: $276528\n",
                fill("{{PREMIUM:$#0.00}},{{PREMIUM:$#,##0.00}},{{LOSS:$#,##0.00}},{{NOTHING:$0.00}},Total: {{PREMIUM:$0}}", LF));
    }

    @Test
    void spacesAroundAFormatDoNotCount() {
        assertEquals("2026,10/31/2026\n", fill("{{ REPORT_YEAR : 0 }},{{YTD_END: MM/dd/yyyy }}", LF));
    }

    @Test
    void quotesAroundAFieldStay() {
        data.put("CODE", "01");
        data.put("NAME", "Smith, \"Al\"");
        assertEquals("""
                "01","Smith, ""Al""\","To Smith, ""Al""\"
                """, fill("""
                "{{CODE}}","{{NAME}}",To {{NAME}}
                """, LF));
    }

    @Test
    void aValueCantStartAFormulaInAFieldWithText() {
        data.put("EVIL", "=1+1");
        data.put("LOSS", -5);
        data.put("NOTHING", null);
        assertEquals("'=1+1 x,'=1+1,'-5=1+1,-5 USD,Note =1+1,\"=\"\"=1+1\"\"\"\n",
                fill("{{EVIL}} x,{{NOTHING}}{{EVIL}},{{LOSS}}{{EVIL}},{{LOSS}} USD,Note {{EVIL}},=\"{{EVIL}}\"", LF));
        assertEquals("=1+1 x\n", fill("{{EVIL}} x", LF.protectFormulas(false)));
    }

    @Test
    void insideABlockTheListsNameMayBeWritten() {
        // As in Excel templates, {{list.field}} also reads the item inside its own block.
        assertEquals("01\n02\n", fill("{{#each dwp}}\n{{dwp.COMPANY_CD}}\n{{/each}}", LF));
    }

    @Test
    void aLineWithAListsFieldsIsWrittenPerItem() {
        assertEquals("H\nD,01,150000.50,2026\nD,02,80000.00,2026\nT\n",
                fill("H\nD,{{dwp.COMPANY_CD}},{{dwp.WRITTEN_PREMIUM}},{{REPORT_YEAR}}\nT", LF));
    }

    @Test
    void withoutItemsNoLineIsWritten() {
        data.put("dwp", List.of());
        data.put("totals", row("COMPANIES", 0L, "WRITTEN_PREMIUM", null));
        assertEquals("Company\nTotal,\n",
                fill("Company\n{{#each dwp}}\n{{COMPANY_CD}}\n{{/each}}\n{{dwp.COMPANY_CD}}\nTotal,{{totals.WRITTEN_PREMIUM}}", LF));
    }

    @Test
    void ifAndUnlessShowLines() {
        data.put("dwp", List.of());
        data.put("SNAPSHOT", true);
        assertEquals("no premiums\nsnapshot\n", fill(
                "{{#if dwp}}\nsome\n{{/if}}\n{{#unless dwp}}\nno premiums\n{{/unless}}\n{{#if SNAPSHOT}}\nsnapshot\n{{/if}}", LF));
    }

    @Test
    void nestedListsAndTheRoot() {
        // Each company with its own surcharges.
        data.put("dwp", List.of(
                row("COMPANY_CD", "01", "surcharge", List.of(surcharge("01", "1011.00", "Late filing surcharge"),
                        surcharge("01", "9", "Too late"))),
                row("COMPANY_CD", "02", "surcharge", List.of())));
        assertEquals("D,01\nS,Late filing surcharge,2026\nS,Too late,2026\nD,02\n", fill(
                "{{#each dwp}}\nD,{{COMPANY_CD}}\n{{#each surcharge}}\nS,{{SURCHARGE_TEXT}},{{@root.REPORT_YEAR}}\n{{/each}}\n{{/each}}", LF));
    }

    @Test
    void severalBlocksAndBlankLinesAsWritten() {
        assertEquals("DWP\n01\n02\n\nSURCHARGE\nLate filing surcharge\nAudit surcharge\n", fill(
                "DWP\n{{#each dwp}}\n{{COMPANY_CD}}\n{{/each}}\n\nSURCHARGE\n{{#each surcharge}}\n{{SURCHARGE_TEXT}}\n{{/each}}\n", LF));
    }

    @Test
    void recordsAndResultSetsAreDataToo() throws Exception {
        record Premium(String COMPANY_CD, BigDecimal WRITTEN_PREMIUM) {
        }
        assertEquals("01,150000.50\n02,80000.00\n", fill("{{dwp.COMPANY_CD}},{{dwp.WRITTEN_PREMIUM}}", LF,
                Map.of("dwp", List.of(new Premium("01", new BigDecimal("150000.50")), new Premium("02", new BigDecimal("80000.00"))))));
        try (Connection connection = DriverManager.getConnection("jdbc:h2:mem:all7-csv")) {
            var dwp = connection.createStatement().executeQuery(
                    "SELECT * FROM (VALUES ('01', 150000.50), ('02', 80000.00)) AS premium(COMPANY_CD, WRITTEN_PREMIUM)");
            assertEquals("01,150000.50\n02,80000.00\n",
                    fill("{{#each dwp}}\n{{COMPANY_CD}},{{WRITTEN_PREMIUM}}\n{{/each}}", LF, Map.of("dwp", dwp)));
        }
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', value = {
            "';'  | D;01     | 'Late; 2nd, notice' | D;01;\"Late; 2nd, notice\"",
            "'|'  | 'D|01'   | 'Late| notice'      | 'D|01|\"Late| notice\"'",
            "'\t' | 'D\t01'  | 'Late, notice'      | 'D\t01\tLate, notice'"})
    void theDelimiterDecidesWhatIsQuoted(char delimiter, String fixed, String value, String expected) {
        data.put("SURCHARGE_TEXT", value);
        assertEquals(expected + "\r\n",
                fill(fixed + delimiter + "{{SURCHARGE_TEXT}}", CsvTemplateOptions.defaults().delimiter(delimiter)));
    }

    @Test
    void valuesWithLineBreaksAreQuoted() {
        data.put("SURCHARGE_TEXT", "Late filing\nsurcharge");
        assertEquals("\"Late filing\nsurcharge\"\r\n", fill("{{SURCHARGE_TEXT}}", CsvTemplateOptions.defaults()));
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '"', value = {"=1+2 | '=1+2", "+1 | '+1", "-x | '-x", "@SUM(A1) | '@SUM(A1)", "a=b | a=b"})
    void textThatLooksLikeAFormulaIsProtected(String value, String written) {
        data.put("SURCHARGE_TEXT", value);
        assertEquals(written + "\n", fill("{{SURCHARGE_TEXT}}", LF));
        assertEquals(value + "\n", fill("{{SURCHARGE_TEXT}}", LF.protectFormulas(false)));
    }

    @Test
    void numbersAreNeverProtectedOrInScientificNotation() {
        data.putAll(Map.of("WRITTEN_PREMIUM", -5, "SURCHARGE_AMT", new BigDecimal("1E+7"), "DIA_RATE", 0.1,
                "COMPANIES", 12345678901234L, "STANDARD_PREMIUM", new BigDecimal("-0.50")));
        assertEquals("-5,10000000,0.1,12345678901234,-0.50\n",
                fill("{{WRITTEN_PREMIUM}},{{SURCHARGE_AMT}},{{DIA_RATE}},{{COMPANIES}},{{STANDARD_PREMIUM}}", LF));
    }

    @Test
    void datesUseTheirFormatOrTheTextFormats() {
        data.putAll(Map.of("YTD_END", LocalDate.of(2026, 10, 31), "RUN_TIMESTAMP", LocalDateTime.of(2026, 10, 31, 14, 5),
                "PREMIUM_MONTH", Timestamp.valueOf("2026-01-02 03:04:05"), "SNAPSHOT", true,
                "SURCHARGE_MONTH", OffsetDateTime.of(2026, 1, 2, 3, 0, 0, 0, ZoneOffset.ofHours(-6))));
        CsvTemplateOptions options = LF.zone(All7.CST)
                .textFormats(DateTimeFormatter.ofPattern("dd/MM/yyyy"), DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm"),
                        DateTimeFormatter.ofPattern("HH:mm"));
        assertEquals("31/10/2026,10/31/2026,2026-10-31 14:05,20260102,true,2026-01-02 03:00\n", fill(
                "{{YTD_END}},{{YTD_END:MM/dd/yyyy}},{{RUN_TIMESTAMP}},{{PREMIUM_MONTH:yyyyMMdd}},{{SNAPSHOT}},{{SURCHARGE_MONTH}}",
                options));
    }

    @Test
    void nullIsAnEmptyFieldAndListsAreJoined() {
        data.put("ACCOUNT_NAME", null);
        data.put("COMPANIES", List.of("01", "02"));
        assertEquals(",\"01,02\"\n", fill("{{ACCOUNT_NAME}},{{COMPANIES}}", LF));
    }

    @Test
    void theByteOrderMarkAndTheLineEnding() {
        data.put("ACCOUNT_NAME", "é");
        byte[] written = CsvTemplateEngine.render("{{ACCOUNT_NAME}}", data, CsvTemplateOptions.defaults().bom(true));
        assertArrayEquals(new byte[] {(byte) 0xEF, (byte) 0xBB, (byte) 0xBF, (byte) 0xC3, (byte) 0xA9, '\r', '\n'}, written);
    }

    @Test
    void windows1252IsWrittenAsSuch() {
        Charset windows1252 = Charset.forName("windows-1252");
        data.put("ACCOUNT_NAME", "café");
        assertArrayEquals("café\n".getBytes(windows1252),
                CsvTemplateEngine.render("{{ACCOUNT_NAME}}", data, LF.charset(windows1252)));
        TemplateException bom = assertThrows(TemplateException.class,
                () -> CsvTemplateEngine.render(All7.csvTemplate(), data, LF.charset(windows1252).bom(true)));
        assertEquals("A byte order mark is only for Unicode charsets, not windows-1252", bom.getMessage());
    }

    @Test
    void aValueThatTheCharsetCantHoldFails() {
        data.put("ACCOUNT_NAME", "Zürich ✓");
        TemplateException failure = assertThrows(TemplateException.class,
                () -> fill("{{ACCOUNT_NAME}}", LF.charset(Charset.forName("windows-1252"))));
        assertEquals("line 1, {{ACCOUNT_NAME}}: the value has characters that windows-1252 can't hold", failure.getMessage());
    }

    @Test
    void strictModeNamesWhatIsMissingWithItsLine() {
        String template = "{{YTD_THRU}}\n{{#each dwp}}\n{{dwp.STANDARD_PREMIUM}}\n{{/each}}";
        MissingTemplateDataException failure = assertThrows(MissingTemplateDataException.class,
                () -> fill(template, LF.strict(true)));
        assertEquals(Map.of("YTD_THRU", "line 1", "dwp.STANDARD_PREMIUM", "line 3"), failure.missing());
        assertEquals("\n\n\n", fill(template, LF));
    }

    @Test
    void aFormatThatDoesNotSuitTheValueFailsWithTheRow() {
        TemplateException failure = assertThrows(TemplateException.class,
                () -> fill("{{#each dwp}}\n{{COMPANY_CD:0.00}}\n{{/each}}", LF));
        assertEquals("line 2, {{COMPANY_CD:0.00}}, row 1: a format is only for numbers and dates", failure.getMessage());
    }

    @Test
    void aLineRepeatsForOneListOnly() {
        TemplateException failure = assertThrows(TemplateException.class,
                () -> fill("{{dwp.COMPANY_CD}},{{surcharge.CO_CODE}}", LF));
        assertEquals("line 1: a line repeats for one list, but it uses dwp and surcharge; use {{#each dwp}} around it",
                failure.getMessage());
    }

    @Test
    void aBrokenTemplateFailsBeforeAnythingIsWritten() {
        TemplateSyntaxException failure = assertThrows(TemplateSyntaxException.class,
                () -> fill("{{#each dwp}}\nD,x{{COMPANY_CD", LF));
        assertEquals(List.of("line 2: 'x{{COMPANY_CD' has a {{ or }} that is not part of a placeholder; write {{name}},"
                + " {{list.field}} or {{name:format}}", "line 1: {{#each dwp}} has no {{/each}}"), failure.problems());
    }

    @Test
    void aFileIsOnlyReplacedWhenTheRenderSucceeds(@TempDir Path folder) throws Exception {
        Path output = folder.resolve("all7/quicksolver_all7_ytd_202610.csv");
        CsvTemplateEngine.render(All7.csvTemplatePath(), output, data, LF);
        assertEquals(ALL7_CSV, Files.readString(output));
        data.remove("totals");
        assertThrows(MissingTemplateDataException.class,
                () -> CsvTemplateEngine.render(All7.csvTemplatePath(), output, data, LF.strict(true)));
        assertEquals(ALL7_CSV, Files.readString(output));
    }

    private String fill(String template, CsvTemplateOptions options) {
        return fill(template, options, new HashMap<>(data));
    }

    private static String fill(String template, CsvTemplateOptions options, Object data) {
        return new String(CsvTemplateEngine.render(template, data, options), options.charset());
    }
}
