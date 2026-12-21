package com.tx.template.csv;

import com.tx.template.data.TemplateData;
import com.tx.template.exception.TemplateException;
import com.tx.template.exception.TemplateSyntaxException;
import com.tx.template.io.AtomicFiles;
import lombok.extern.slf4j.Slf4j;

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
 * Fills a CSV template ({@link CsvTemplate}) with data from a map, a record or a JavaBean. Values are quoted when
 * needed, so they never change the file's layout.
 */
@Slf4j
public final class CsvTemplateEngine {

    private static final char BOM = '﻿';

    private CsvTemplateEngine() {
    }

    /**
     * Renders a template file to an output file. The output file changes only when rendering succeeds.
     *
     * @param template the template file, read as UTF-8
     * @param output   file to write; its parent folders are created if needed
     * @param data     the values for the template
     * @param options delimiter, character set and other settings; {@code null} for the defaults
     * @throws TemplateSyntaxException if the template has mistakes
     * @throws TemplateException        if a value cannot be written or a file cannot be read or written
     */
    public static void render(Path template, Path output, Object data, CsvTemplateOptions options) {
        if (template == null || output == null) {
            throw new TemplateException("CSV template and output paths are required");
        }
        long started = System.nanoTime();
        int[] lines = new int[1];
        try {
            String text = Files.readString(template, StandardCharsets.UTF_8);
            AtomicFiles.write(output, out -> lines[0] = fill(text, out, data, options));
        } catch (IOException exception) {
            throw new TemplateException("Failed to render CSV template: " + template, exception);
        }
        log.info("CSV template {} rendered to {}: {} lines in {} ms", template.getFileName(), output.getFileName(),
                lines[0], (System.nanoTime() - started) / 1_000_000);
    }

    /**
     * Renders a template read from a reader into a stream.
     *
     * @param template reads the template's text
     * @param output   stream to write to; it is flushed and left open
     * @param data     the values for the template
     * @param options delimiter, character set and other settings; {@code null} for the defaults
     * @throws TemplateSyntaxException if the template has mistakes
     * @throws TemplateException        if the template cannot be read or a value cannot be written
     */
    public static void render(Reader template, OutputStream output, Object data, CsvTemplateOptions options) {
        StringWriter text = new StringWriter();
        try {
            template.transferTo(text);
        } catch (IOException exception) {
            throw new TemplateException("Failed to read the CSV template", exception);
        }
        render(text.toString(), output, data, options);
    }

    /**
     * Renders a template's text into bytes.
     *
     * @param template the template's text
     * @param data     the values for the template
     * @param options delimiter, character set and other settings; {@code null} for the defaults
     * @return the CSV file's bytes
     * @throws TemplateSyntaxException if the template has mistakes
     * @throws TemplateException        if a value cannot be written
     */
    public static byte[] render(String template, Object data, CsvTemplateOptions options) {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        render(template, out, data, options);
        return out.toByteArray();
    }

    /**
     * Renders a template's text into a stream.
     *
     * @param template the template's text
     * @param output   stream to write to; it is flushed and left open
     * @param data     the values for the template
     * @param options delimiter, character set and other settings; {@code null} for the defaults
     * @throws TemplateSyntaxException if the template has mistakes
     * @throws TemplateException        if a value cannot be written
     */
    public static void render(String template, OutputStream output, Object data, CsvTemplateOptions options) {
        long started = System.nanoTime();
        int lines = fill(template, output, data, options);
        log.info("CSV template rendered: {} lines in {} ms", lines, (System.nanoTime() - started) / 1_000_000);
    }

    /** Checks and renders the template, and returns the number of lines written. */
    private static int fill(String template, OutputStream output, Object data, CsvTemplateOptions options) {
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
        log.debug("Rendering a CSV template: delimiter '{}', {}{}, strict {}", settings.delimiter(),
                settings.charset().name(), settings.bom() ? " with BOM" : "", settings.strict());
        try {
            return new Filling(settings, new TemplateData(data, settings.strict(), settings.dates()), output).fill(parsed);
        } catch (UncheckedIOException exception) {
            throw new TemplateException("Failed to write the CSV file", exception.getCause());
        }
    }

    /** The state of one render: the settings, the data and the output. */
    private static final class Filling {

        private final CsvTemplateOptions options;
        private final TemplateData data;
        private final CharsetEncoder encoder;
        private final Writer out;
        private int lines;

        /**
         * Creates a render.
         *
         * @param options the render's settings
         * @param data    the values for the template
         * @param output  stream to write to
         */
        Filling(CsvTemplateOptions options, TemplateData data, OutputStream output) {
            this.options = options;
            this.data = data;
            this.encoder = options.charset().newEncoder();
            this.out = new BufferedWriter(new OutputStreamWriter(output, options.charset()));
        }

        /**
         * Writes the whole template.
         *
         * @param template the parsed template
         * @return the number of lines written
         */
        int fill(CsvTemplate template) {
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
            return lines;
        }

        /**
         * Writes a list of template parts, repeating {@code #each} blocks and skipping hidden {@code #if} blocks.
         *
         * @param row the list item the parts are for, for messages, such as {@code ", row 3"}; empty for none
         */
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

        /** Writes a line, or one line per item when it uses a list's fields. */
        private void line(CsvTemplate.Line line, TemplateData scope, String row) throws IOException {
            data.at("line " + line.number());
            String list = null;
            for (CsvTemplate.Field field : line.fields().stream().flatMap(field -> pieces(field).stream()).toList()) {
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

        /** Writes one line with its values, checking each against the character set. */
        private void write(CsvTemplate.Line line, TemplateData scope, String row) throws IOException {
            char delimiter = options.delimiter();
            StringBuilder text = new StringBuilder();
            for (int i = 0; i < line.fields().size(); i++) {
                if (i > 0) {
                    text.append(delimiter);
                }
                CsvTemplate.Field field = line.fields().get(i);
                if (field instanceof CsvTemplate.Text fixed) {
                    text.append(text(line, fixed));
                } else if (field instanceof CsvTemplate.Placeholder placeholder) {
                    Object value = scope.get(placeholder.path());
                    text.append(CsvValues.field(text(line, placeholder, value, row), delimiter,
                            options.protectFormulas() && CsvValues.isText(value)));
                } else if (field instanceof CsvTemplate.Mixed mixed) {
                    text.append(mixed(line, mixed, scope, row));
                }
            }
            out.write(text.toString());
            out.write(options.lineSeparator());
            lines++;
        }

        /** Returns a field of text and values as written in the file. */
        private String mixed(CsvTemplate.Line line, CsvTemplate.Mixed field, TemplateData scope, String row) {
            StringBuilder content = new StringBuilder();
            boolean startsWithValue = false;
            boolean hasTextValue = false;
            for (CsvTemplate.Field piece : field.pieces()) {
                boolean first = content.isEmpty();
                if (piece instanceof CsvTemplate.Text fixed) {
                    content.append(text(line, fixed));
                } else if (piece instanceof CsvTemplate.Placeholder placeholder) {
                    Object value = scope.get(placeholder.path());
                    content.append(text(line, placeholder, value, row));
                    startsWithValue |= first && !content.isEmpty();
                    hasTextValue |= CsvValues.isText(value);
                }
            }
            // A formula that the template itself starts is meant; one that the data starts is not.
            String written = CsvValues.field(content.toString(), options.delimiter(),
                    options.protectFormulas() && startsWithValue && hasTextValue);
            return field.quoted() && !written.startsWith("\"") ? '"' + written + '"' : written;
        }

        /** Returns the template's own text, checked against the character set. */
        private String text(CsvTemplate.Line line, CsvTemplate.Text fixed) {
            if (!encoder.canEncode(fixed.text())) {
                throw new TemplateException("line " + line.number() + ": the template has characters that "
                        + options.charset().name() + " can't hold");
            }
            return fixed.text();
        }

        /** Returns a value's text, checked against the character set. */
        private String text(CsvTemplate.Line line, CsvTemplate.Placeholder placeholder, Object value, String row) {
            String where = "line " + line.number() + ", " + placeholder + row;
            String text;
            try {
                text = CsvValues.text(value, placeholder.format(), data.dates());
            } catch (IllegalArgumentException invalid) {
                throw new TemplateException(where + ": " + invalid.getMessage());
            }
            if (!encoder.canEncode(text)) {
                throw new TemplateException(where + ": the value has characters that " + options.charset().name()
                        + " can't hold");
            }
            return text;
        }

        /** Returns a field's texts and placeholders; the field itself when it is only one. */
        private static List<CsvTemplate.Field> pieces(CsvTemplate.Field field) {
            return field instanceof CsvTemplate.Mixed mixed ? mixed.pieces() : List.of(field);
        }
    }
}
