package com.tx.template.csv;

import com.tx.template.exception.TemplateException;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayOutputStream;
import java.math.BigDecimal;
import java.nio.charset.Charset;
import java.nio.charset.StandardCharsets;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

/** Writes rows as a CSV file without a template. */
class CsvTableTest {

    private static final CsvTemplateOptions LF = CsvTemplateOptions.defaults().lineSeparator("\n");

    @Test
    void headerThenOneLinePerRowInColumnOrder() {
        assertEquals("""
                ID,NAME,AMOUNT,STARTS
                1,Auto,125000.50,2026-03-01
                2,"Home, Contents",,2026-04-15
                3,"Say ""Hi"" Ltd",0.0000001,
                """, write(List.of("ID", "NAME", "AMOUNT", "STARTS"), List.of(
                row("STARTS", LocalDate.of(2026, 3, 1), "AMOUNT", new BigDecimal("125000.50"), "ID", 1L, "NAME", "Auto"),
                row("ID", 2L, "NAME", "Home, Contents", "AMOUNT", null, "STARTS", LocalDate.of(2026, 4, 15)),
                row("ID", 3L, "NAME", "Say \"Hi\" Ltd", "AMOUNT", 1.0E-7, "STARTS", null)), LF));
    }

    @Test
    void anEmptyFirstFieldStillHasItsDelimiter() {
        assertEquals("A,B\n,x\n,\n", write(List.of("A", "B"),
                List.of(row("A", null, "B", "x"), row("A", "", "B", null)), LF));
    }

    @Test
    void noRowsGiveTheHeaderOnly() {
        assertEquals("ID,NAME\r\n", write(List.of("ID", "NAME"), List.of(), CsvTemplateOptions.defaults()));
    }

    @Test
    void settingsApply() {
        CsvTemplateOptions options = LF.delimiter(';')
                .textFormats(DateTimeFormatter.ofPattern("dd.MM.yyyy"), DateTimeFormatter.ofPattern("dd.MM.yyyy HH:mm"),
                        DateTimeFormatter.ofPattern("HH:mm"));
        assertEquals("DAY;AT;NOTE\n01.03.2026;01.03.2026 14:30;\"a;b\"\n",
                write(List.of("DAY", "AT", "NOTE"), List.of(row("DAY", LocalDate.of(2026, 3, 1),
                        "AT", LocalDateTime.of(2026, 3, 1, 14, 30), "NOTE", "a;b")), options));
    }

    @Test
    void formulasAreProtectedInTextOnly() {
        assertEquals("NOTE,N\n'=1+1,-5\n", write(List.of("NOTE", "N"), List.of(row("NOTE", "=1+1", "N", -5)), LF));
        assertEquals("NOTE,N\n=1+1,-5\n", write(List.of("NOTE", "N"), List.of(row("NOTE", "=1+1", "N", -5)),
                LF.protectFormulas(false)));
    }

    @Test
    void aByteOrderMarkComesFirst() {
        byte[] file = bytes(List.of("A"), List.of(row("A", "é")), LF.bom(true));
        assertArrayEquals("﻿A\né\n".getBytes(StandardCharsets.UTF_8), file);
    }

    @Test
    void aValueTheCharsetCantHoldNamesItsRowAndColumn() {
        CsvTemplateOptions windows = LF.charset(Charset.forName("windows-1252"));
        TemplateException failure = assertThrows(TemplateException.class, () -> bytes(List.of("ID", "NAME"),
                List.of(row("ID", 1, "NAME", "ok"), row("ID", 2, "NAME", "東京")), windows));
        assertEquals("row 2, column NAME: the value has characters that windows-1252 can't hold", failure.getMessage());
    }

    @Test
    void binaryDataFails() {
        TemplateException failure = assertThrows(TemplateException.class,
                () -> bytes(List.of("DOC"), List.of(row("DOC", new byte[] {1})), LF));
        assertEquals("row 1, column DOC: the value is binary data, which a CSV file can't hold", failure.getMessage());
    }

    @Test
    void aColumnARowDoesNotHaveIsEmpty() {
        assertEquals("A,B\n1,\n", write(List.of("A", "B"), List.of(row("A", 1)), LF));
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

    private static Map<String, Object> row(Object... keysAndValues) {
        Map<String, Object> row = new HashMap<>();
        for (int i = 0; i < keysAndValues.length; i += 2) {
            row.put((String) keysAndValues[i], keysAndValues[i + 1]);
        }
        return row;
    }
}
