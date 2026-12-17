package com.tx.template.csv;

import com.tx.template.All7;
import com.tx.template.exception.TemplateException;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayOutputStream;
import java.math.BigDecimal;
import java.nio.charset.Charset;
import java.nio.charset.StandardCharsets;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.List;
import java.util.Map;

import static com.tx.template.All7.row;
import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

/** Writes the rows of a query as a CSV file without a template: the All7 report's premiums and surcharges. */
class CsvTableTest {

    private static final CsvTemplateOptions LF = CsvTemplateOptions.defaults().lineSeparator("\n");

    @Test
    void thePremiumsAsAPlainCsvFile() {
        assertEquals("""
                COMPANY_CD,WRITTEN_PREMIUM,DIA_RATE
                01,150000.50,2.36
                02,80000.00,2.38
                """, write(List.of("COMPANY_CD", "WRITTEN_PREMIUM", "DIA_RATE"), All7.dwp(), LF));
    }

    @Test
    void headerThenOneLinePerRowInColumnOrder() {
        assertEquals("""
                COMPANY_CD,SURCHARGE_TEXT,SURCHARGE_AMT,SURCHARGE_MONTH
                01,Late filing surcharge,1011.00,2026-02-01
                02,"Audit, 2nd notice",,2026-05-01
                03,"Say ""Hi"" surcharge",0.0000001,
                """, write(List.of("COMPANY_CD", "SURCHARGE_TEXT", "SURCHARGE_AMT", "SURCHARGE_MONTH"), List.of(
                row("SURCHARGE_MONTH", LocalDate.of(2026, 2, 1), "SURCHARGE_AMT", new BigDecimal("1011.00"),
                        "COMPANY_CD", "01", "SURCHARGE_TEXT", "Late filing surcharge"),
                row("COMPANY_CD", "02", "SURCHARGE_TEXT", "Audit, 2nd notice", "SURCHARGE_AMT", null,
                        "SURCHARGE_MONTH", LocalDate.of(2026, 5, 1)),
                row("COMPANY_CD", "03", "SURCHARGE_TEXT", "Say \"Hi\" surcharge", "SURCHARGE_AMT", 1.0E-7,
                        "SURCHARGE_MONTH", null)), LF));
    }

    @Test
    void anEmptyFirstFieldStillHasItsDelimiter() {
        assertEquals("SURCHARGE_TEXT,COMPANY_CD\n,01\n,\n", write(List.of("SURCHARGE_TEXT", "COMPANY_CD"),
                List.of(row("SURCHARGE_TEXT", null, "COMPANY_CD", "01"), row("SURCHARGE_TEXT", "", "COMPANY_CD", null)), LF));
    }

    @Test
    void noRowsGiveTheHeaderOnly() {
        assertEquals("COMPANY_CD,WRITTEN_PREMIUM\r\n",
                write(List.of("COMPANY_CD", "WRITTEN_PREMIUM"), List.of(), CsvTemplateOptions.defaults()));
    }

    @Test
    void settingsApply() {
        CsvTemplateOptions options = LF.delimiter(';')
                .textFormats(DateTimeFormatter.ofPattern("dd.MM.yyyy"), DateTimeFormatter.ofPattern("dd.MM.yyyy HH:mm"),
                        DateTimeFormatter.ofPattern("HH:mm"));
        assertEquals("PREMIUM_MONTH;RUN_TIMESTAMP;SURCHARGE_TEXT\n01.03.2026;01.03.2026 14:30;\"Late; filed\"\n",
                write(List.of("PREMIUM_MONTH", "RUN_TIMESTAMP", "SURCHARGE_TEXT"), List.of(row("PREMIUM_MONTH",
                        LocalDate.of(2026, 3, 1), "RUN_TIMESTAMP", LocalDateTime.of(2026, 3, 1, 14, 30),
                        "SURCHARGE_TEXT", "Late; filed")), options));
    }

    @Test
    void formulasAreProtectedInTextOnly() {
        List<String> columns = List.of("SURCHARGE_TEXT", "SURCHARGE_AMT");
        List<Map<String, Object>> rows = List.of(row("SURCHARGE_TEXT", "=1+1", "SURCHARGE_AMT", -5));
        assertEquals("SURCHARGE_TEXT,SURCHARGE_AMT\n'=1+1,-5\n", write(columns, rows, LF));
        assertEquals("SURCHARGE_TEXT,SURCHARGE_AMT\n=1+1,-5\n", write(columns, rows, LF.protectFormulas(false)));
    }

    @Test
    void aByteOrderMarkComesFirst() {
        byte[] file = bytes(List.of("ACCOUNT_NAME"), List.of(row("ACCOUNT_NAME", "é")), LF.bom(true));
        assertArrayEquals("\uFEFFACCOUNT_NAME\né\n".getBytes(StandardCharsets.UTF_8), file);
    }

    @Test
    void aValueTheCharsetCantHoldNamesItsRowAndColumn() {
        CsvTemplateOptions windows = LF.charset(Charset.forName("windows-1252"));
        TemplateException failure = assertThrows(TemplateException.class, () -> bytes(List.of("COMPANY_CD", "SURCHARGE_TEXT"),
                List.of(row("COMPANY_CD", "01", "SURCHARGE_TEXT", "ok"), row("COMPANY_CD", "02", "SURCHARGE_TEXT", "東京")), windows));
        assertEquals("row 2, column SURCHARGE_TEXT: the value has characters that windows-1252 can't hold", failure.getMessage());
    }

    @Test
    void binaryDataFails() {
        TemplateException failure = assertThrows(TemplateException.class,
                () -> bytes(List.of("SURCHARGE_DOC"), List.of(row("SURCHARGE_DOC", new byte[] {1})), LF));
        assertEquals("row 1, column SURCHARGE_DOC: the value is binary data, which a CSV file can't hold", failure.getMessage());
    }

    @Test
    void aColumnARowDoesNotHaveIsEmpty() {
        assertEquals("COMPANY_CD,DIA_RATE\n01,\n", write(List.of("COMPANY_CD", "DIA_RATE"), List.of(row("COMPANY_CD", "01")), LF));
    }

    @Test
    void noColumnsFail() {
        assertThrows(TemplateException.class, () -> bytes(List.of(), List.of(), LF));
    }

    private static String write(List<String> columns, List<Map<String, Object>> rows, CsvTemplateOptions options) {
        return new String(bytes(columns, rows, options), StandardCharsets.UTF_8);
    }

    private static byte[] bytes(List<String> columns, List<Map<String, Object>> rows, CsvTemplateOptions options) {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        CsvTable.write(columns, rows, out, options);
        return out.toByteArray();
    }
}
