package com.tx.template.csv;

import com.tx.template.data.TemplateDates;

import java.nio.charset.Charset;
import java.nio.charset.StandardCharsets;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.util.EnumMap;
import java.util.Map;
import java.util.Objects;

/**
 * Settings for one {@link CsvTemplateEngine} render. Immutable; start from {@link #defaults()} and chain the settings
 * to change:
 *
 * <pre>{@code
 * CsvTemplateOptions options = CsvTemplateOptions.defaults()
 *         .delimiter(';')
 *         .charset(Charset.forName("windows-1252"))
 *         .strict(true);
 * }</pre>
 */
public final class CsvTemplateOptions {

    private static final CsvTemplateOptions DEFAULTS = new CsvTemplateOptions(',', StandardCharsets.UTF_8, false, "\r\n",
            true, false, null, TemplateDates.defaultTextFormats());

    private final char delimiter;
    private final Charset charset;
    private final boolean bom;
    private final String lineSeparator;
    private final boolean protectFormulas;
    private final boolean strict;
    /** {@code null}: the JVM's default zone at the time of each render. */
    private final ZoneId zone;
    private final Map<TemplateDates.Kind, DateTimeFormatter> textFormats;

    private CsvTemplateOptions(char delimiter, Charset charset, boolean bom, String lineSeparator, boolean protectFormulas,
                               boolean strict, ZoneId zone, Map<TemplateDates.Kind, DateTimeFormatter> textFormats) {
        this.delimiter = delimiter;
        this.charset = charset;
        this.bom = bom;
        this.lineSeparator = lineSeparator;
        this.protectFormulas = protectFormulas;
        this.strict = strict;
        this.zone = zone;
        this.textFormats = Map.copyOf(textFormats);
    }

    /**
     * Comma, UTF-8 without a byte order mark, CRLF line ends (RFC 4180), formulas protected, lenient (missing keys
     * give empty fields), instants in the JVM's time zone, dates as {@code 2026-03-01 14:30:00}.
     */
    public static CsvTemplateOptions defaults() {
        return DEFAULTS;
    }

    /** The character between fields, such as {@code ','}, {@code ';'}, {@code '|'} or {@code '\t'}. */
    public CsvTemplateOptions delimiter(char delimiter) {
        if (delimiter == '"' || delimiter == '\r' || delimiter == '\n' || delimiter == '{' || delimiter == '}') {
            throw new IllegalArgumentException("'" + delimiter + "' can't be a delimiter");
        }
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /** The file's character set; a value or text it can't hold fails the render. */
    public CsvTemplateOptions charset(Charset charset) {
        return new CsvTemplateOptions(delimiter, Objects.requireNonNull(charset, "charset"), bom, lineSeparator,
                protectFormulas, strict, zone, textFormats);
    }

    /** Whether the file starts with a byte order mark, which makes Excel read UTF-8 correctly. Unicode charsets only. */
    public CsvTemplateOptions bom(boolean bom) {
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /** What ends each line: {@code "\r\n"} or {@code "\n"}. */
    public CsvTemplateOptions lineSeparator(String lineSeparator) {
        if (!"\r\n".equals(lineSeparator) && !"\n".equals(lineSeparator)) {
            throw new IllegalArgumentException("A line ends with \\r\\n or \\n");
        }
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /**
     * Whether a text value starting with {@code = + - @}, a tab or a carriage return gets a {@code '} first, so a
     * spreadsheet shows it rather than running it as a formula (CSV injection). Numbers are never changed.
     */
    public CsvTemplateOptions protectFormulas(boolean protectFormulas) {
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /**
     * Strict mode: a placeholder or marker naming a key that is not in the data fails the render with a
     * {@link com.tx.template.exception.MissingTemplateDataException} listing every such key and its line. A key that
     * is present with a {@code null} value is not missing. The exception comes at the end, after the lines were
     * written to the stream: render to a {@link java.nio.file.Path}, which is only replaced on success, or discard the
     * stream.
     */
    public CsvTemplateOptions strict(boolean strict) {
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /** Time zone that instants ({@code Instant}, {@code OffsetDateTime}, {@code java.util.Date}) are shown in. */
    public CsvTemplateOptions zone(ZoneId zone) {
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict,
                Objects.requireNonNull(zone, "zone"), textFormats);
    }

    /** Java formats for dates without a format of their own in the template: dates, date-times and times. */
    public CsvTemplateOptions textFormats(DateTimeFormatter date, DateTimeFormatter dateTime, DateTimeFormatter time) {
        Map<TemplateDates.Kind, DateTimeFormatter> formats = new EnumMap<>(TemplateDates.Kind.class);
        formats.put(TemplateDates.Kind.DATE, Objects.requireNonNull(date, "date"));
        formats.put(TemplateDates.Kind.DATE_TIME, Objects.requireNonNull(dateTime, "dateTime"));
        formats.put(TemplateDates.Kind.TIME, Objects.requireNonNull(time, "time"));
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, formats);
    }

    public char delimiter() {
        return delimiter;
    }

    public Charset charset() {
        return charset;
    }

    public boolean bom() {
        return bom;
    }

    public String lineSeparator() {
        return lineSeparator;
    }

    public boolean protectFormulas() {
        return protectFormulas;
    }

    public boolean strict() {
        return strict;
    }

    /** The zone instants are shown in; the JVM's current default unless set. */
    public ZoneId zone() {
        return zone == null ? ZoneId.systemDefault() : zone;
    }

    /** How dates are written in one render. */
    TemplateDates dates() {
        return new TemplateDates(zone(), TemplateDates.defaultCellFormats(), textFormats);
    }
}
