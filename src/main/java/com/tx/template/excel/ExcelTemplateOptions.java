package com.tx.template.excel;

import com.tx.template.data.TemplateDates;

import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.util.EnumMap;
import java.util.Map;
import java.util.Objects;

/**
 * Settings for an {@link ExcelTemplateEngine} render. Immutable: start from {@link #defaults()} and chain
 * the settings to change.
 *
 * <pre>{@code
 * ExcelTemplateOptions options = ExcelTemplateOptions.defaults()
 *         .strict(true)
 *         .zone(ZoneId.of("America/Chicago"))
 *         .dateFormat("dd-mmm-yyyy");
 * }</pre>
 */
public final class ExcelTemplateOptions {

    private static final ExcelTemplateOptions DEFAULTS = new ExcelTemplateOptions(false, null,
            TemplateDates.defaultCellFormats(), TemplateDates.defaultTextFormats());

    private final boolean strict;
    /** {@code null} means the JVM's default zone at the time of each render. */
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
     * Returns the default settings: missing keys render blank, instants use the JVM's time zone, dates in
     * General cells use Excel's short date format, and dates in text look like {@code 2026-03-01 14:30:00}.
     *
     * @return the default settings
     */
    public static ExcelTemplateOptions defaults() {
        return DEFAULTS;
    }

    /**
     * Sets strict mode. In strict mode a template key that is not in the data fails the render with a
     * {@link com.tx.template.exception.MissingTemplateDataException}, and nothing is written. A key present
     * with a {@code null} value is not missing.
     *
     * @param strict {@code true} to fail on missing keys
     * @return new settings with this change
     */
    public ExcelTemplateOptions strict(boolean strict) {
        return new ExcelTemplateOptions(strict, zone, cellFormats, textFormats);
    }

    /**
     * Sets the time zone that instants such as {@code Instant}, {@code OffsetDateTime} and
     * {@code java.util.Date} are shown in. Local dates and times are written as they are.
     *
     * @param zone time zone for instants
     * @return new settings with this change
     */
    public ExcelTemplateOptions zone(ZoneId zone) {
        return new ExcelTemplateOptions(strict, Objects.requireNonNull(zone, "zone"), cellFormats, textFormats);
    }

    /**
     * Sets the Excel number format for dates written to a General cell.
     *
     * @param excelFormat Excel format, such as {@code dd-mmm-yyyy}
     * @return new settings with this change
     */
    public ExcelTemplateOptions dateFormat(String excelFormat) {
        return withCellFormat(TemplateDates.Kind.DATE, excelFormat);
    }

    /**
     * Sets the Excel number format for date-times written to a General cell.
     *
     * @param excelFormat Excel format, such as {@code dd-mmm-yyyy hh:mm}
     * @return new settings with this change
     */
    public ExcelTemplateOptions dateTimeFormat(String excelFormat) {
        return withCellFormat(TemplateDates.Kind.DATE_TIME, excelFormat);
    }

    /**
     * Sets the Excel number format for times written to a General cell.
     *
     * @param excelFormat Excel format, such as {@code hh:mm}
     * @return new settings with this change
     */
    public ExcelTemplateOptions timeFormat(String excelFormat) {
        return withCellFormat(TemplateDates.Kind.TIME, excelFormat);
    }

    /**
     * Sets the Java formats for dates written as text, such as in {@code Due: {{due}}} or in Text cells.
     *
     * @param date     format for dates
     * @param dateTime format for date-times
     * @param time     format for times
     * @return new settings with this change
     */
    public ExcelTemplateOptions textFormats(DateTimeFormatter date, DateTimeFormatter dateTime, DateTimeFormatter time) {
        Map<TemplateDates.Kind, DateTimeFormatter> formats = new EnumMap<>(TemplateDates.Kind.class);
        formats.put(TemplateDates.Kind.DATE, Objects.requireNonNull(date, "date"));
        formats.put(TemplateDates.Kind.DATE_TIME, Objects.requireNonNull(dateTime, "dateTime"));
        formats.put(TemplateDates.Kind.TIME, Objects.requireNonNull(time, "time"));
        return new ExcelTemplateOptions(strict, zone, cellFormats, formats);
    }

    /** Tells whether missing keys fail the render. */
    public boolean strict() {
        return strict;
    }

    /** Returns the time zone instants are shown in: the zone set, or the JVM's current default. */
    public ZoneId zone() {
        return zone == null ? ZoneId.systemDefault() : zone;
    }

    /** Creates the date writer for one render; it keeps the cell styles it makes for that render's workbook. */
    TemplateDates dates() {
        return new TemplateDates(zone(), cellFormats, textFormats);
    }

    /** Returns new settings with the Excel format for one kind of date changed. */
    private ExcelTemplateOptions withCellFormat(TemplateDates.Kind kind, String excelFormat) {
        Map<TemplateDates.Kind, String> formats = new EnumMap<>(cellFormats);
        formats.put(kind, Objects.requireNonNull(excelFormat, "excelFormat"));
        return new ExcelTemplateOptions(strict, zone, formats, textFormats);
    }
}
