package com.tx.template.csv;

import com.tx.template.data.TemplateDates;
import com.tx.template.exception.TemplateException;

import java.io.BufferedWriter;
import java.io.IOException;
import java.io.OutputStream;
import java.io.OutputStreamWriter;
import java.io.Writer;
import java.nio.charset.CharsetEncoder;
import java.util.List;
import java.util.Map;

/**
 * Writes rows as a plain CSV file, without a template: a header line with the column names, then one line per row
 * with its values in the same order. Values are written as in a template without formats ({@link CsvValues}):
 * {@code null} is an empty field, a number is never in scientific notation, a date uses the options' text formats.
 *
 * <pre>{@code
 * CsvTable.write(List.of("ID", "AMOUNT"), rows, out, CsvTemplateOptions.defaults().bom(true));
 * }</pre>
 *
 * <p>A value that can't be written (binary data, a character the charset can't hold) fails with a
 * {@link TemplateException} that names its row and column. The {@code strict} option does not apply: a column a row
 * does not have is an empty field.</p>
 */
public final class CsvTable {

    private static final char BOM = '﻿';

    private CsvTable() {
    }

    /**
     * @param columns the header, and the key of each value in a row, in the file's order
     * @param rows    the values of each row by column name
     * @param output  flushed and left open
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
    }

    /** @param column the field's place in the line, from 0 */
    private static void append(StringBuilder line, int column, String field, char delimiter) {
        if (column > 0) {
            line.append(delimiter);
        }
        line.append(field);
    }

    private static void end(Writer out, StringBuilder line, CsvTemplateOptions settings) throws IOException {
        out.write(line.toString());
        out.write(settings.lineSeparator());
        line.setLength(0);
    }
}
