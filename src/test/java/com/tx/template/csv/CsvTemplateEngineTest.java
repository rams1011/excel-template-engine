package com.tx.template.csv;

import com.tx.template.exception.MissingTemplateDataException;
import com.tx.template.exception.TemplateException;
import com.tx.template.exception.TemplateSyntaxException;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.math.BigDecimal;
import java.nio.charset.Charset;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.OffsetDateTime;
import java.time.ZoneId;
import java.time.ZoneOffset;
import java.time.format.DateTimeFormatter;
import java.util.Arrays;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

/** Fills CSV templates. */
class CsvTemplateEngineTest {

    private static final CsvTemplateOptions LF = CsvTemplateOptions.defaults().lineSeparator("\n");

    private final Map<String, Object> data = new LinkedHashMap<>(Map.of("REPORT_YEAR", 2026));

    @Test
    void headingRowsAndTrailer() {
        rows("dwp", row("CO", "01", "LINE", "Auto", "PREMIUM", new BigDecimal("125000.5")),
                row("CO", "02", "LINE", "Home, Contents", "PREMIUM", new BigDecimal("98000")),
                row("CO", "03", "LINE", "Say \"Hi\" Ltd", "PREMIUM", new BigDecimal("-1500.25")));
        data.put("totals", row("N", 3L, "PREMIUM", new BigDecimal("221500.25")));
        assertEquals("""
                H,ALL7,2026
                D,01,Auto,125000.50
                D,02,"Home, Contents",98000.00
                D,03,"Say ""Hi"" Ltd",-1500.25
                T,3,"221,500.25"
                """, fill("""
                H,ALL7,{{REPORT_YEAR}}
                {{#each dwp}}
                D,{{co}},{{LINE}},{{PREMIUM:0.00}}
                {{/each}}
                T,{{totals.N}},{{totals.PREMIUM:#,##0.00}}
                """, LF));
    }

    /** As in Excel templates, {{list.field}} also reads the item inside its own block. */
    @Test
    void insideABlockTheListsNameMayBeWritten() {
        rows("dwp", row("CO", "01"), row("CO", "02"));
        assertEquals("01\n02\n", fill("{{#each dwp}}\n{{dwp.CO}}\n{{/each}}", LF));
    }

    @Test
    void aLineWithAListsFieldsIsWrittenPerItem() {
        rows("dwp", row("CO", "01", "P", 1), row("CO", "02", "P", 2));
        assertEquals("H\nD,01,1,2026\nD,02,2,2026\nT\n", fill("H\nD,{{dwp.CO}},{{dwp.P}},{{REPORT_YEAR}}\nT", LF));
    }

    @Test
    void withoutItemsNoLineIsWritten() {
        rows("dwp");
        data.put("totals", row("N", 0L, "PREMIUM", null));
        assertEquals("Company\nTotal,\n",
                fill("Company\n{{#each dwp}}\n{{CO}}\n{{/each}}\n{{dwp.CO}}\nTotal,{{totals.PREMIUM}}", LF));
    }

    @Test
    void ifAndUnlessShowLines() {
        rows("dwp");
        data.put("FLAG", true);
        assertEquals("no data\nflag\n",
                fill("{{#if dwp}}\nsome\n{{/if}}\n{{#unless dwp}}\nno data\n{{/unless}}\n{{#if FLAG}}\nflag\n{{/if}}", LF));
    }

    @Test
    void nestedListsAndTheRoot() {
        rows("orders", row("ID", 1, "lines", List.of(row("SKU", "a"), row("SKU", "b"))), row("ID", 2, "lines", List.of()));
        assertEquals("O,1\nL,a,2026\nL,b,2026\nO,2\n",
                fill("{{#each orders}}\nO,{{ID}}\n{{#each lines}}\nL,{{SKU}},{{@root.REPORT_YEAR}}\n{{/each}}\n{{/each}}", LF));
    }

    @Test
    void severalBlocksAndBlankLinesAsWritten() {
        rows("a", row("X", 1), row("X", 2));
        rows("b", row("Y", "z"));
        assertEquals("A\n1\n2\n\nB\nz\n", fill("A\n{{#each a}}\n{{X}}\n{{/each}}\n\nB\n{{#each b}}\n{{Y}}\n{{/each}}\n", LF));
    }

    @Test
    void recordsAndResultSetsAreDataToo() throws Exception {
        record Item(String sku, int qty) {
        }
        assertEquals("a,1\nb,2\n", fill("{{items.sku}},{{items.qty}}", LF, Map.of("items", List.of(new Item("a", 1), new Item("b", 2)))));
        try (Connection connection = DriverManager.getConnection("jdbc:h2:mem:csv")) {
            var rows = connection.createStatement().executeQuery("SELECT * FROM (VALUES (1, 'x'), (2, 'y')) AS t(N, S)");
            assertEquals("1,x\n2,y\n", fill("{{#each rows}}\n{{N}},{{S}}\n{{/each}}", LF, Map.of("rows", rows)));
        }
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', value = {
            "';'  | a;b      | 'a;b,c'   | a;b;\"a;b,c\"",
            "'|'  | 'a|b'    | 'a|b'      | 'a|b|\"a|b\"'",
            "'\t' | 'a\tb'   | 'a,b'      | 'a\tb\ta,b'"})
    void theDelimiterDecidesWhatIsQuoted(char delimiter, String fixed, String value, String expected) {
        data.put("V", value);
        assertEquals(expected + "\r\n", fill(fixed + delimiter + "{{V}}", CsvTemplateOptions.defaults().delimiter(delimiter)));
    }

    @Test
    void valuesWithLineBreaksAreQuoted() {
        data.put("V", "two\nlines");
        assertEquals("\"two\nlines\"\r\n", fill("{{V}}", CsvTemplateOptions.defaults()));
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '"', value = {"=1+2 | '=1+2", "+1 | '+1", "-x | '-x", "@SUM(A1) | '@SUM(A1)", "a=b | a=b"})
    void textThatLooksLikeAFormulaIsProtected(String value, String written) {
        data.put("V", value);
        assertEquals(written + "\n", fill("{{V}}", LF));
        assertEquals(value + "\n", fill("{{V}}", LF.protectFormulas(false)));
    }

    @Test
    void numbersAreNeverProtectedOrInScientificNotation() {
        data.putAll(Map.of("A", -5, "B", new BigDecimal("1E+7"), "C", 0.1, "D", 12345678901234L, "E", new BigDecimal("-0.50")));
        assertEquals("-5,10000000,0.1,12345678901234,-0.50\n", fill("{{A}},{{B}},{{C}},{{D}},{{E}}", LF));
    }

    @Test
    void datesUseTheirFormatOrTheTextFormats() {
        data.putAll(Map.of("D", LocalDate.of(2026, 10, 31), "T", LocalDateTime.of(2026, 10, 31, 14, 5),
                "S", Timestamp.valueOf("2026-01-02 03:04:05"), "B", true,
                "O", OffsetDateTime.of(2026, 1, 2, 3, 0, 0, 0, ZoneOffset.UTC)));
        CsvTemplateOptions options = LF.zone(ZoneId.of("Asia/Kolkata"))
                .textFormats(DateTimeFormatter.ofPattern("dd/MM/yyyy"), DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm"),
                        DateTimeFormatter.ofPattern("HH:mm"));
        assertEquals("31/10/2026,10/31/2026,2026-10-31 14:05,20260102,true,2026-01-02 08:30\n",
                fill("{{D}},{{D:MM/dd/yyyy}},{{T}},{{S:yyyyMMdd}},{{B}},{{O}}", options));
    }

    @Test
    void nullIsAnEmptyFieldAndListsAreJoined() {
        data.put("N", null);
        data.put("L", List.of("MA", "NH"));
        assertEquals(",\"MA,NH\"\n", fill("{{N}},{{L}}", LF));
    }

    @Test
    void theByteOrderMarkAndTheLineEnding() {
        byte[] written = CsvTemplateEngine.render("é", data, CsvTemplateOptions.defaults().bom(true));
        assertArrayEquals(new byte[] {(byte) 0xEF, (byte) 0xBB, (byte) 0xBF, (byte) 0xC3, (byte) 0xA9, '\r', '\n'}, written);
    }

    @Test
    void windows1252IsWrittenAsSuch() {
        Charset windows1252 = Charset.forName("windows-1252");
        data.put("V", "café");
        assertArrayEquals("café\n".getBytes(windows1252), CsvTemplateEngine.render("{{V}}", data, LF.charset(windows1252)));
        TemplateException bom = assertThrows(TemplateException.class,
                () -> CsvTemplateEngine.render("x", data, LF.charset(windows1252).bom(true)));
        assertEquals("A byte order mark is only for Unicode charsets, not windows-1252", bom.getMessage());
    }

    @Test
    void aValueThatTheCharsetCantHoldFails() {
        data.put("V", "Zürich ✓");
        TemplateException failure = assertThrows(TemplateException.class,
                () -> fill("{{V}}", LF.charset(Charset.forName("windows-1252"))));
        assertEquals("line 1, {{V}}: the value has characters that windows-1252 can't hold", failure.getMessage());
    }

    @Test
    void strictModeNamesWhatIsMissingWithItsLine() {
        rows("dwp", row("CO", "01", "LINE", "Auto"));
        MissingTemplateDataException failure = assertThrows(MissingTemplateDataException.class,
                () -> fill("{{NOPE}}\n{{#each dwp}}\n{{dwp.PREMIUM}}\n{{/each}}", LF.strict(true)));
        assertEquals(Map.of("NOPE", "line 1", "dwp.PREMIUM", "line 3"), failure.missing());
        assertEquals("\n\n", fill("{{NOPE}}\n{{#each dwp}}\n{{dwp.PREMIUM}}\n{{/each}}", LF));
    }

    @Test
    void aFormatThatDoesNotSuitTheValueFailsWithTheRow() {
        rows("dwp", row("CO", "01"));
        TemplateException failure = assertThrows(TemplateException.class, () -> fill("{{#each dwp}}\n{{CO:0.00}}\n{{/each}}", LF));
        assertEquals("line 2, {{CO:0.00}}, row 1: a format is only for numbers and dates", failure.getMessage());
    }

    @Test
    void aLineRepeatsForOneListOnly() {
        rows("a", row("X", 1));
        rows("b", row("Y", 2));
        TemplateException failure = assertThrows(TemplateException.class, () -> fill("{{a.X}},{{b.Y}}", LF));
        assertEquals("line 1: a line repeats for one list, but it uses a and b; use {{#each a}} around it", failure.getMessage());
    }

    @Test
    void aBrokenTemplateFailsBeforeAnythingIsWritten() {
        TemplateSyntaxException failure = assertThrows(TemplateSyntaxException.class, () -> fill("{{#each dwp}}\nx,y{{z}}", LF));
        assertEquals(List.of("line 2: 'y{{z}}': a placeholder must be the whole field, without other text or quotes around"
                + " it; values are quoted when they need it", "line 1: {{#each dwp}} has no {{/each}}"), failure.problems());
    }

    @Test
    void aFileIsOnlyReplacedWhenTheRenderSucceeds(@TempDir Path folder) throws Exception {
        Path template = Files.writeString(folder.resolve("t.csv.tmpl"), "{{REPORT_YEAR}},{{V}}\n");
        Path output = folder.resolve("out/r.csv");
        data.put("V", "x");
        CsvTemplateEngine.render(template, output, data, LF);
        assertEquals("2026,x\n", Files.readString(output));
        data.remove("V");
        assertThrows(MissingTemplateDataException.class, () -> CsvTemplateEngine.render(template, output, data, LF.strict(true)));
        assertEquals("2026,x\n", Files.readString(output));
    }

    @SafeVarargs
    private void rows(String list, Map<String, Object>... rows) {
        data.put(list, Arrays.asList(rows));
    }

    private static Map<String, Object> row(Object... namesAndValues) {
        Map<String, Object> row = new LinkedHashMap<>();
        for (int i = 0; i < namesAndValues.length; i += 2) {
            row.put((String) namesAndValues[i], namesAndValues[i + 1]);
        }
        return row;
    }

    private String fill(String template, CsvTemplateOptions options) {
        return fill(template, options, new HashMap<>(data));
    }

    private static String fill(String template, CsvTemplateOptions options, Object data) {
        return new String(CsvTemplateEngine.render(template, data, options), options.charset());
    }
}
