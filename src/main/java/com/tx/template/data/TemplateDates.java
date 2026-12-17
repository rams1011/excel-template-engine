package com.tx.template.data;

import org.apache.poi.ss.usermodel.DateUtil;

import java.time.Instant;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.time.OffsetDateTime;
import java.time.ZoneId;
import java.time.ZonedDateTime;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.Calendar;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.function.Function;
import java.util.function.Supplier;

/**
 * Converts date and time values to Excel date numbers and text for one render. Local values and JDBC dates are
 * used as they are; instants such as {@link Instant} and {@link java.util.Date} are shown in the render's zone.
 */
public final class TemplateDates {

    /** What a date value holds, which decides its format. */
    public enum Kind { DATE, DATE_TIME, TIME }

    private static final List<Function<String, Object>> PARSERS = List.of(
            LocalDate::parse, LocalDateTime::parse, OffsetDateTime::parse, ZonedDateTime::parse, LocalTime::parse);

    private final ZoneId zone;
    private final Map<Kind, String> cellFormats;
    private final Map<Kind, DateTimeFormatter> textFormats;
    private final Map<Long, Short> styles = new HashMap<>();
    private boolean use1904;

    /**
     * Creates the date settings for a render.
     *
     * @param zone        zone that instants are shown in
     * @param cellFormats Excel number format per kind, for a cell whose format is General
     * @param textFormats Java format per kind, for dates written as text
     */
    public TemplateDates(ZoneId zone, Map<Kind, String> cellFormats, Map<Kind, DateTimeFormatter> textFormats) {
        this.zone = Objects.requireNonNull(zone, "zone");
        this.cellFormats = Map.copyOf(cellFormats);
        this.textFormats = Map.copyOf(textFormats);
    }

    /**
     * Returns the default date settings: the JVM's zone, Excel's short date formats and ISO-style text.
     *
     * @return the default settings
     */
    public static TemplateDates defaults() {
        return new TemplateDates(ZoneId.systemDefault(), defaultCellFormats(), defaultTextFormats());
    }

    /**
     * Returns Excel's built-in date formats, which Excel shows in the reader's regional style.
     *
     * @return {@code m/d/yy}, {@code m/d/yy h:mm} and {@code h:mm:ss} by kind
     */
    public static Map<Kind, String> defaultCellFormats() {
        return Map.of(Kind.DATE, "m/d/yy", Kind.DATE_TIME, "m/d/yy h:mm", Kind.TIME, "h:mm:ss");
    }

    /**
     * Returns the default text formats.
     *
     * @return formats that give {@code 2026-03-01}, {@code 2026-03-01 14:30:00} and {@code 14:30:00}, by kind
     */
    public static Map<Kind, DateTimeFormatter> defaultTextFormats() {
        return Map.of(Kind.DATE, DateTimeFormatter.ISO_LOCAL_DATE,
                Kind.DATE_TIME, DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss"),
                Kind.TIME, DateTimeFormatter.ofPattern("HH:mm:ss"));
    }

    /**
     * Sets whether the workbook counts dates from 1904, as old Mac files do, instead of 1900.
     *
     * @param use1904 {@code true} for the 1904 date system
     */
    public void use1904(boolean use1904) {
        this.use1904 = use1904;
    }

    /**
     * Returns the kind of a date or time value.
     *
     * @param value any value
     * @return the kind, or {@code null} when the value is not a date or time
     */
    public static Kind kind(Object value) {
        if (value instanceof LocalDate || value instanceof java.sql.Date) {
            return Kind.DATE;
        }
        if (value instanceof LocalTime || value instanceof java.sql.Time) {
            return Kind.TIME;
        }
        if (value instanceof LocalDateTime || value instanceof java.util.Date || value instanceof Instant
                || value instanceof OffsetDateTime || value instanceof ZonedDateTime || value instanceof Calendar) {
            return Kind.DATE_TIME;
        }
        return null;
    }

    /**
     * Converts a date or time to an Excel date number.
     *
     * @param value any value
     * @return the date number, or {@code null} when the value is not a date or is before Excel's first date
     */
    public Double serial(Object value) {
        Kind kind = kind(value);
        if (kind == null) {
            return null;
        }
        if (kind == Kind.TIME) {
            LocalTime time = time(value);
            return time.toNanoOfDay() / 86_400_000_000_000d;
        }
        double serial = DateUtil.getExcelDate(localDateTime(value), use1904);
        return serial < 0 ? null : serial;
    }

    /**
     * Formats a date or time with this render's text format.
     *
     * @param value any value
     * @return the text, or {@code null} when the value is not a date or time
     */
    public String text(Object value) {
        Kind kind = kind(value);
        if (kind == null) {
            return null;
        }
        DateTimeFormatter format = textFormats.get(kind);
        return switch (kind) {
            case DATE -> format.format(localDateTime(value).toLocalDate());
            case TIME -> format.format(time(value));
            case DATE_TIME -> format.format(localDateTime(value));
        };
    }

    /**
     * Converts a date or time to the local value it shows, with instants in this render's zone.
     *
     * @param value any value
     * @return a local date, date-time or time, or {@code null} when the value is not a date or time
     */
    public java.time.temporal.Temporal local(Object value) {
        Kind kind = kind(value);
        if (kind == null) {
            return null;
        }
        return switch (kind) {
            case DATE -> localDateTime(value).toLocalDate();
            case TIME -> time(value);
            case DATE_TIME -> localDateTime(value);
        };
    }

    /**
     * Returns the Excel format for a kind of date, used in cells whose format is General.
     *
     * @param kind the kind of date
     * @return the Excel number format
     */
    public String cellFormat(Kind kind) {
        return cellFormats.get(kind);
    }

    /**
     * Reads ISO text as a date or time, for a cell with a date format.
     *
     * @param text text such as {@code 2026-03-01}, {@code 2026-03-01 14:30:00} or {@code 2026-03-01T14:30:00-06:00}
     * @return the date or time, or {@code null} when the text is not one
     */
    public static Object parse(String text) {
        String value = text.trim();
        if (value.length() < 5 || !Character.isDigit(value.charAt(0))) {
            return null;
        }
        String iso = value.length() > 10 && value.charAt(10) == ' ' ? value.substring(0, 10) + 'T' + value.substring(11) : value;
        for (Function<String, Object> parser : PARSERS) {
            try {
                return parser.apply(iso);
            } catch (DateTimeParseException notThisOne) {
                // Try the next format.
            }
        }
        return null;
    }

    /**
     * Returns the dated copy of a cell style, creating it once per style and kind, so a column of dates adds
     * one style instead of one per row.
     *
     * @param baseStyle index of the template cell's style
     * @param kind      the kind of date
     * @param create    creates the style and returns its index
     * @return index of the dated style
     */
    public short style(short baseStyle, Kind kind, Supplier<Short> create) {
        return styles.computeIfAbsent(((long) baseStyle << 8) | kind.ordinal(), key -> create.get());
    }

    /** Converts a date or date-time to a local date-time, with instants in this render's zone. */
    private LocalDateTime localDateTime(Object value) {
        if (value instanceof LocalDateTime dateTime) {
            return dateTime;
        }
        if (value instanceof LocalDate date) {
            return date.atStartOfDay();
        }
        if (value instanceof java.sql.Date date) {
            return date.toLocalDate().atStartOfDay();
        }
        if (value instanceof java.sql.Timestamp timestamp) {
            return timestamp.toLocalDateTime();
        }
        if (value instanceof java.util.Date date) {
            return LocalDateTime.ofInstant(date.toInstant(), zone);
        }
        if (value instanceof Instant instant) {
            return LocalDateTime.ofInstant(instant, zone);
        }
        if (value instanceof OffsetDateTime dateTime) {
            return dateTime.atZoneSameInstant(zone).toLocalDateTime();
        }
        if (value instanceof ZonedDateTime dateTime) {
            return dateTime.withZoneSameInstant(zone).toLocalDateTime();
        }
        if (value instanceof Calendar calendar) {
            return LocalDateTime.ofInstant(calendar.toInstant(), zone);
        }
        throw new IllegalArgumentException("Not a date: " + value);
    }

    /** Converts a time value to a local time. */
    private static LocalTime time(Object value) {
        return value instanceof java.sql.Time time ? time.toLocalTime() : (LocalTime) value;
    }
}
