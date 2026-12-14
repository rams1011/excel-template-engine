package com.tx.template.csv;

import com.tx.template.data.TemplateData;
import com.tx.template.exception.TemplateException;
import com.tx.template.exception.TemplateSyntaxException;
import com.tx.template.io.AtomicFiles;

import java.io.BufferedWriter;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.io.OutputStreamWriter;
import java.io.Reader;
import java.io.StringWriter;
import java.io.UncheckedIOException;
import java.io.Writer;
import java.nio.charset.CharsetEncoder;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;

/**
 * Fills a CSV template ({@link CsvTemplate}) from data: a {@link java.util.Map}, a record or a JavaBean, the same as
 * {@link com.tx.template.excel.ExcelTemplateEngine}. Values are quoted when they need it, so they never change the
 * file's form.
 *
 * <p>A template with mistakes fails with a {@link TemplateSyntaxException} before anything is written. A value that
 * can't be written (a format that does not suit it, a character the charset can't hold) fails with a
 * {@link TemplateException}.</p>
 */
public final class CsvTemplateEngine {

    private static final char BOM = '﻿';

    private CsvTemplateEngine() {
    }

    /**
     * Renders {@code template}, read as UTF-8, to {@code output}, creating parent directories if needed.
     * {@code output} only changes once rendering succeeded.
     */
    public static void render(Path template, Path output, Object data, CsvTemplateOptions options) {
        if (template == null || output == null) {
            throw new TemplateException("CSV template and output paths are required");
        }
        try {
            String text = Files.readString(template, StandardCharsets.UTF_8);
            AtomicFiles.write(output, out -> render(text, out, data, options));
        } catch (IOException exception) {
            throw new TemplateException("Failed to render CSV template: " + template, exception);
        }
    }

    /** Renders the template read from {@code template} into {@code output}. */
    public static void render(Reader template, OutputStream output, Object data, CsvTemplateOptions options) {
        StringWriter text = new StringWriter();
        try {
            template.transferTo(text);
        } catch (IOException exception) {
            throw new TemplateException("Failed to read the CSV template", exception);
        }
        render(text.toString(), output, data, options);
    }

    /** Renders {@code template}, the template's text, into a byte array. */
    public static byte[] render(String template, Object data, CsvTemplateOptions options) {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        render(template, out, data, options);
        return out.toByteArray();
    }

    /** Renders {@code template}, the template's text, into {@code output}, which is flushed and left open. */
    public static void render(String template, OutputStream output, Object data, CsvTemplateOptions options) {
        if (template == null || output == null) {
            throw new TemplateException("CSV template and output stream are required");
        }
        CsvTemplateOptions settings = options == null ? CsvTemplateOptions.defaults() : options;
        CsvTemplate parsed = CsvTemplate.parse(template, settings.delimiter());
        if (!parsed.problems().isEmpty()) {
            throw new TemplateSyntaxException(parsed.problems());
        }
        if (settings.bom() && !settings.charset().newEncoder().canEncode(BOM)) {
            throw new TemplateException("A byte order mark is only for Unicode charsets, not " + settings.charset().name());
        }
        try {
            new Filling(settings, new TemplateData(data, settings.strict(), settings.dates()), output).fill(parsed);
        } catch (UncheckedIOException exception) {
            throw new TemplateException("Failed to write the CSV file", exception.getCause());
        }
    }

    /** One render. */
    private static final class Filling {

        private final CsvTemplateOptions options;
        private final TemplateData data;
        private final CharsetEncoder encoder;
        private final Writer out;

        Filling(CsvTemplateOptions options, TemplateData data, OutputStream output) {
            this.options = options;
            this.data = data;
            this.encoder = options.charset().newEncoder();
            this.out = new BufferedWriter(new OutputStreamWriter(output, options.charset()));
        }

        void fill(CsvTemplate template) {
            try {
                if (options.bom()) {
                    out.write(BOM);
                }
                parts(template.parts(), data, "");
                out.flush();
            } catch (IOException exception) {
                throw new UncheckedIOException(exception);
            }
            data.checkNoneMissing();
        }

        /** @param row which item the lines are for, for messages: {@code ", row 3"}, or empty */
        private void parts(List<CsvTemplate.Part> parts, TemplateData scope, String row) throws IOException {
            for (CsvTemplate.Part part : parts) {
                if (part instanceof CsvTemplate.Line line) {
                    line(line, scope, row);
                } else if (part instanceof CsvTemplate.Block block) {
                    data.at("line " + block.number());
                    switch (block.kind()) {
                        case EACH -> {
                            List<?> items = scope.listAt(block.path());
                            for (int i = 0; i < items.size(); i++) {
                                parts(block.parts(), scope.forTableRow(block.path(), items.get(i)), ", row " + (i + 1));
                            }
                        }
                        case IF -> {
                            if (scope.isTruthy(block.path())) {
                                parts(block.parts(), scope, row);
                            }
                        }
                        case UNLESS -> {
                            if (!scope.isTruthy(block.path())) {
                                parts(block.parts(), scope, row);
                            }
                        }
                    }
                }
            }
        }

        /** A line, or one per item if it names a list's fields. */
        private void line(CsvTemplate.Line line, TemplateData scope, String row) throws IOException {
            data.at("line " + line.number());
            String list = null;
            for (CsvTemplate.Field field : line.fields()) {
                if (field instanceof CsvTemplate.Placeholder placeholder) {
                    String key = scope.tableKey(placeholder.path());
                    if (key != null && list != null && !key.equalsIgnoreCase(list)) {
                        throw new TemplateException("line " + line.number() + ": a line repeats for one list, but it uses "
                                + list + " and " + key + "; use {{#each " + list + "}} around it");
                    }
                    list = key != null ? key : list;
                }
            }
            if (list == null) {
                write(line, scope, row);
                return;
            }
            List<?> items = scope.listAt(list);
            for (int i = 0; i < items.size(); i++) {
                write(line, scope.forTableRow(list, items.get(i)), ", row " + (i + 1));
            }
        }

        private void write(CsvTemplate.Line line, TemplateData scope, String row) throws IOException {
            char delimiter = options.delimiter();
            StringBuilder text = new StringBuilder();
            for (int i = 0; i < line.fields().size(); i++) {
                if (i > 0) {
                    text.append(delimiter);
                }
                CsvTemplate.Field field = line.fields().get(i);
                if (field instanceof CsvTemplate.Text fixed) {
                    if (!encoder.canEncode(fixed.text())) {
                        throw new TemplateException("line " + line.number() + ": the template has characters that "
                                + options.charset().name() + " can't hold");
                    }
                    text.append(fixed.text());
                } else if (field instanceof CsvTemplate.Placeholder placeholder) {
                    Object value = scope.get(placeholder.path());
                    String where = "line " + line.number() + ", " + placeholder + row;
                    String valueText;
                    try {
                        valueText = CsvValues.text(value, placeholder.format(), data.dates());
                    } catch (IllegalArgumentException invalid) {
                        throw new TemplateException(where + ": " + invalid.getMessage());
                    }
                    if (!encoder.canEncode(valueText)) {
                        throw new TemplateException(where + ": the value has characters that " + options.charset().name()
                                + " can't hold");
                    }
                    text.append(CsvValues.field(valueText, delimiter, options.protectFormulas() && CsvValues.isText(value)));
                }
            }
            out.write(text.toString());
            out.write(options.lineSeparator());
        }
    }
}
