package com.tx.excel.template;

import com.tx.excel.template.data.TemplateDates;

import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.util.EnumMap;
import java.util.Map;
import java.util.Objects;

/**
 * Settings for one {@link ExcelTemplateEngine} render. Immutable; start from {@link #defaults()} and
 * chain the settings to change:
 *
 * <pre>{@code
 * ExcelTemplateOptions options = ExcelTemplateOptions.defaults()
 *         .strict(true)
 *         .zone(ZoneId.of("Asia/Kolkata"))
 *         .dateFormat("dd-mmm-yyyy");
 * }</pre>
 */
public final class ExcelTemplateOptions {

    private static final ExcelTemplateOptions DEFAULTS = new ExcelTemplateOptions(false, null,
            TemplateDates.defaultCellFormats(), TemplateDates.defaultTextFormats());

    private final boolean strict;
    /** {@code null}: the JVM's default zone at the time of each render. */
    private final ZoneId zone;
    private final Map<TemplateDates.Kind, String> cellFormats;
    private final Map<TemplateDates.Kind, DateTimeFormatter> textFormats;

    private ExcelTemplateOptions(boolean strict, ZoneId zone, Map<TemplateDates.Kind, String> cellFormats,
                                 Map<TemplateDates.Kind, DateTimeFormatter> textFormats) {
        this.strict = strict;
        this.zone = zone;
        this.cellFormats = Map.copyOf(cellFormats);
        this.textFormats = Map.copyOf(textFormats);
    }

    /**
     * Lenient (missing keys render blank); instants shown in the JVM's time zone; dates in General cells
     * formatted with Excel's regional short date; dates in text as {@code 2026-03-01 14:30:00}.
     */
    public static ExcelTemplateOptions defaults() {
        return DEFAULTS;
    }

    /**
     * Strict mode: a placeholder or {@code #each}/{@code #if} marker naming a key that is not in the data
     * fails the render with a {@link com.tx.excel.template.exception.MissingTemplateDataException} listing
     * every such key and where the template uses it; nothing is written. A key that is present with a
     * {@code null} value is not missing, and neither are the fields of the blank row an empty one-row table
     * keeps.
     */
    public ExcelTemplateOptions strict(boolean strict) {
        return new ExcelTemplateOptions(strict, zone, cellFormats, textFormats);
    }

    /**
     * Time zone that instants ({@code Instant}, {@code OffsetDateTime}, {@code ZonedDateTime},
     * {@code java.util.Date}) are shown in; Excel dates have none. Local dates and times, and JDBC
     * {@code DATE}/{@code TIMESTAMP}/{@code TIME} values, are written as they are.
     */
    public ExcelTemplateOptions zone(ZoneId zone) {
        return new ExcelTemplateOptions(strict, Objects.requireNonNull(zone, "zone"), cellFormats, textFormats);
    }

    /** Excel number format for dates placed in a General-formatted cell, such as {@code dd-mmm-yyyy}. */
    public ExcelTemplateOptions dateFormat(String excelFormat) {
        return withCellFormat(TemplateDates.Kind.DATE, excelFormat);
    }

    /** Excel number format for date-times placed in a General cell, such as {@code dd-mmm-yyyy hh:mm}. */
    public ExcelTemplateOptions dateTimeFormat(String excelFormat) {
        return withCellFormat(TemplateDates.Kind.DATE_TIME, excelFormat);
    }

    /** Excel number format for times placed in a General cell, such as {@code hh:mm}. */
    public ExcelTemplateOptions timeFormat(String excelFormat) {
        return withCellFormat(TemplateDates.Kind.TIME, excelFormat);
    }

    /**
     * Java formats for dates written as text (in {@code Due: {{due}}}, in Text-formatted cells, inside
     * formula text): one each for dates, date-times and times.
     */
    public ExcelTemplateOptions textFormats(DateTimeFormatter date, DateTimeFormatter dateTime, DateTimeFormatter time) {
        Map<TemplateDates.Kind, DateTimeFormatter> formats = new EnumMap<>(TemplateDates.Kind.class);
        formats.put(TemplateDates.Kind.DATE, Objects.requireNonNull(date, "date"));
        formats.put(TemplateDates.Kind.DATE_TIME, Objects.requireNonNull(dateTime, "dateTime"));
        formats.put(TemplateDates.Kind.TIME, Objects.requireNonNull(time, "time"));
        return new ExcelTemplateOptions(strict, zone, cellFormats, formats);
    }

    public boolean strict() {
        return strict;
    }

    /** The zone instants are shown in; the JVM's current default unless set. */
    public ZoneId zone() {
        return zone == null ? ZoneId.systemDefault() : zone;
    }

    /** A fresh date writer for one render (it keeps the styles it makes in that render's workbook). */
    TemplateDates dates() {
        return new TemplateDates(zone(), cellFormats, textFormats);
    }

    private ExcelTemplateOptions withCellFormat(TemplateDates.Kind kind, String excelFormat) {
        Map<TemplateDates.Kind, String> formats = new EnumMap<>(cellFormats);
        formats.put(kind, Objects.requireNonNull(excelFormat, "excelFormat"));
        return new ExcelTemplateOptions(strict, zone, formats, textFormats);
    }
}
