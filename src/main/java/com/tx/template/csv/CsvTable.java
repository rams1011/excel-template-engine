package com.tx.template.csv;

import com.tx.template.data.TemplateDates;
import com.tx.template.exception.TemplateException;
import lombok.extern.slf4j.Slf4j;

import java.io.BufferedWriter;
import java.io.IOException;
import java.io.OutputStream;
import java.io.OutputStreamWriter;
import java.io.Writer;
import java.nio.charset.CharsetEncoder;
import java.util.List;
import java.util.Map;

/**
 * Writes rows as a CSV file without a template: a header line with the column names, then one line per row.
 * A column a row does not have is an empty field.
 *
 * <pre>{@code
 * CsvTable.write(List.of("COMPANY_CD", "WRITTEN_PREMIUM"), rows, out, CsvTemplateOptions.defaults().bom(true));
 * }</pre>
 */
@Slf4j
public final class CsvTable {

    private static final char BOM = '﻿';

    private CsvTable() {
    }

    /**
     * Writes a header line and one line per row.
     *
     * @param columns the column names, in the file's order; each is also the key of a value in a row
     * @param rows    the values of each row by column name
     * @param output  stream to write to; it is flushed and left open
     * @param options delimiter, character set and other settings; {@code null} for the defaults
     * @throws TemplateException if a value cannot be written or the stream fails
     */
    public static void write(List<String> columns, List<? extends Map<String, ?>> rows, OutputStream output,
                             CsvTemplateOptions options) {
        if (columns == null || rows == null || output == null) {
            throw new TemplateException("CSV columns, rows and output stream are required");
        }
        if (columns.isEmpty()) {
            throw new TemplateException("A CSV table needs at least one column");
        }
        CsvTemplateOptions settings = options == null ? CsvTemplateOptions.defaults() : options;
        CharsetEncoder encoder = settings.charset().newEncoder();
        if (settings.bom() && !encoder.canEncode(BOM)) {
            throw new TemplateException("A byte order mark is only for Unicode charsets, not " + settings.charset().name());
        }
        long started = System.nanoTime();
        TemplateDates dates = settings.dates();
        char delimiter = settings.delimiter();
        try {
            Writer out = new BufferedWriter(new OutputStreamWriter(output, settings.charset()));
            if (settings.bom()) {
                out.write(BOM);
            }
            StringBuilder line = new StringBuilder();
            for (int c = 0; c < columns.size(); c++) {
                String column = columns.get(c);
                if (column == null) {
                    throw new TemplateException("A CSV column has no name");
                }
                if (!encoder.canEncode(column)) {
                    throw new TemplateException("column " + column + ": the name has characters that "
                            + settings.charset().name() + " can't hold");
                }
                append(line, c, CsvValues.field(column, delimiter, settings.protectFormulas()), delimiter);
            }
            end(out, line, settings);
            for (int i = 0; i < rows.size(); i++) {
                Map<String, ?> row = rows.get(i);
                for (int c = 0; c < columns.size(); c++) {
                    String column = columns.get(c);
                    Object value = row == null ? null : row.get(column);
                    String where = "row " + (i + 1) + ", column " + column;
                    String text;
                    try {
                        text = CsvValues.text(value, null, dates);
                    } catch (IllegalArgumentException invalid) {
                        throw new TemplateException(where + ": " + invalid.getMessage());
                    }
                    if (!encoder.canEncode(text)) {
                        throw new TemplateException(where + ": the value has characters that " + settings.charset().name()
                                + " can't hold");
                    }
                    append(line, c, CsvValues.field(text, delimiter, settings.protectFormulas() && CsvValues.isText(value)),
                            delimiter);
                }
                end(out, line, settings);
            }
            out.flush();
        } catch (IOException exception) {
            throw new TemplateException("Failed to write the CSV file", exception);
        }
        log.info("CSV table written: {} columns, {} rows in {} ms ({}{})", columns.size(), rows.size(),
                (System.nanoTime() - started) / 1_000_000, settings.charset().name(), settings.bom() ? " with BOM" : "");
    }

    /** Adds a field to the line, after a delimiter unless it is the first field. */
    private static void append(StringBuilder line, int column, String field, char delimiter) {
        if (column > 0) {
            line.append(delimiter);
        }
        line.append(field);
    }

    /** Writes the line with its line end and clears it for the next one. */
    private static void end(Writer out, StringBuilder line, CsvTemplateOptions settings) throws IOException {
        out.write(line.toString());
        out.write(settings.lineSeparator());
        line.setLength(0);
    }
}
