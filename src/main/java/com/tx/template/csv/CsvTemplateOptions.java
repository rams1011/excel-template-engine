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
 * Settings for a CSV render. Immutable: start from {@link #defaults()} and chain the settings to change.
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
    /** {@code null} means the JVM's default zone at the time of each render. */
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
     * Returns the default settings: comma, UTF-8 without a byte order mark, CRLF line ends, formulas protected,
     * missing keys as empty fields, the JVM's time zone and dates as {@code 2026-03-01 14:30:00}.
     *
     * @return the default settings
     */
    public static CsvTemplateOptions defaults() {
        return DEFAULTS;
    }

    /**
     * Sets the character between fields.
     *
     * @param delimiter the character, such as {@code ','}, {@code ';'}, {@code '|'} or a tab
     * @return new settings with this change
     * @throws IllegalArgumentException for a quote, a line break or a brace
     */
    public CsvTemplateOptions delimiter(char delimiter) {
        if (delimiter == '"' || delimiter == '\r' || delimiter == '\n' || delimiter == '{' || delimiter == '}') {
            throw new IllegalArgumentException("'" + delimiter + "' can't be a delimiter");
        }
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /**
     * Sets the file's character set. Text the character set cannot hold fails the render.
     *
     * @param charset the character set
     * @return new settings with this change
     */
    public CsvTemplateOptions charset(Charset charset) {
        return new CsvTemplateOptions(delimiter, Objects.requireNonNull(charset, "charset"), bom, lineSeparator,
                protectFormulas, strict, zone, textFormats);
    }

    /**
     * Sets whether the file starts with a byte order mark, which makes Excel read UTF-8 correctly.
     *
     * @param bom {@code true} to write a byte order mark; only for Unicode character sets
     * @return new settings with this change
     */
    public CsvTemplateOptions bom(boolean bom) {
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /**
     * Sets what ends each line.
     *
     * @param lineSeparator {@code "\r\n"} or {@code "\n"}
     * @return new settings with this change
     * @throws IllegalArgumentException for any other value
     */
    public CsvTemplateOptions lineSeparator(String lineSeparator) {
        if (!"\r\n".equals(lineSeparator) && !"\n".equals(lineSeparator)) {
            throw new IllegalArgumentException("A line ends with \\r\\n or \\n");
        }
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /**
     * Sets whether text starting like a formula gets a {@code '} first, so a spreadsheet shows it instead of
     * running it. Numbers are never changed.
     *
     * @param protectFormulas {@code true} to protect text values
     * @return new settings with this change
     */
    public CsvTemplateOptions protectFormulas(boolean protectFormulas) {
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /**
     * Sets strict mode. In strict mode a template key that is not in the data fails the render with a
     * {@link com.tx.template.exception.MissingTemplateDataException}. The exception comes after the lines are
     * written, so render to a file, which is replaced only on success, or discard the stream.
     *
     * @param strict {@code true} to fail on missing keys
     * @return new settings with this change
     */
    public CsvTemplateOptions strict(boolean strict) {
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, textFormats);
    }

    /**
     * Sets the time zone that instants such as {@code Instant} and {@code java.util.Date} are shown in.
     *
     * @param zone time zone for instants
     * @return new settings with this change
     */
    public CsvTemplateOptions zone(ZoneId zone) {
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict,
                Objects.requireNonNull(zone, "zone"), textFormats);
    }

    /**
     * Sets the Java formats for dates that have no format in the template.
     *
     * @param date     format for dates
     * @param dateTime format for date-times
     * @param time     format for times
     * @return new settings with this change
     */
    public CsvTemplateOptions textFormats(DateTimeFormatter date, DateTimeFormatter dateTime, DateTimeFormatter time) {
        Map<TemplateDates.Kind, DateTimeFormatter> formats = new EnumMap<>(TemplateDates.Kind.class);
        formats.put(TemplateDates.Kind.DATE, Objects.requireNonNull(date, "date"));
        formats.put(TemplateDates.Kind.DATE_TIME, Objects.requireNonNull(dateTime, "dateTime"));
        formats.put(TemplateDates.Kind.TIME, Objects.requireNonNull(time, "time"));
        return new CsvTemplateOptions(delimiter, charset, bom, lineSeparator, protectFormulas, strict, zone, formats);
    }

    /** Returns the character between fields. */
    public char delimiter() {
        return delimiter;
    }

    /** Returns the file's character set. */
    public Charset charset() {
        return charset;
    }

    /** Tells whether the file starts with a byte order mark. */
    public boolean bom() {
        return bom;
    }

    /** Returns what ends each line. */
    public String lineSeparator() {
        return lineSeparator;
    }

    /** Tells whether text starting like a formula is protected. */
    public boolean protectFormulas() {
        return protectFormulas;
    }

    /** Tells whether missing keys fail the render. */
    public boolean strict() {
        return strict;
    }

    /** Returns the time zone instants are shown in: the zone set, or the JVM's current default. */
    public ZoneId zone() {
        return zone == null ? ZoneId.systemDefault() : zone;
    }

    /** Creates the date writer for one render. */
    TemplateDates dates() {
        return new TemplateDates(zone(), TemplateDates.defaultCellFormats(), textFormats);
    }
}
