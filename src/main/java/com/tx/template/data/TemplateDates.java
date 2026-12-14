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
 * How one render turns Java date and time values into Excel dates and text (Excel and CSV templates).
 *
 * <p>Excel dates have no time zone, so every value becomes a wall-clock date and time:</p>
 * <ul>
 *   <li>{@link LocalDate}, {@link LocalDateTime}, {@link LocalTime} as they are;</li>
 *   <li>{@link java.sql.Date}, {@link java.sql.Timestamp} and {@link java.sql.Time} as the database
 *   value they hold ({@code toLocalDate()} and the like), so a {@code TIMESTAMP} column shows what the
 *   database stores;</li>
 *   <li>instants ({@link Instant}, {@link OffsetDateTime}, {@link ZonedDateTime}, {@link java.util.Date},
 *   {@link Calendar}) in the render's time zone, the JVM's default unless set.</li>
 * </ul>
 */
public final class TemplateDates {

    /** What a value holds, which decides its format. */
    public enum Kind { DATE, DATE_TIME, TIME }

    private static final List<Function<String, Object>> PARSERS = List.of(
            LocalDate::parse, LocalDateTime::parse, OffsetDateTime::parse, ZonedDateTime::parse, LocalTime::parse);

    private final ZoneId zone;
    private final Map<Kind, String> cellFormats;
    private final Map<Kind, DateTimeFormatter> textFormats;
    private final Map<Long, Short> styles = new HashMap<>();
    private boolean use1904;

    /**
     * @param zone        zone that instants are shown in
     * @param cellFormats Excel number format per kind, for a cell whose format is General
     * @param textFormats Java format per kind, for dates written as text
     */
    public TemplateDates(ZoneId zone, Map<Kind, String> cellFormats, Map<Kind, DateTimeFormatter> textFormats) {
        this.zone = Objects.requireNonNull(zone, "zone");
        this.cellFormats = Map.copyOf(cellFormats);
        this.textFormats = Map.copyOf(textFormats);
    }

    /** Defaults: JVM zone, Excel's regional short date formats, ISO-style text. */
    public static TemplateDates defaults() {
        return new TemplateDates(ZoneId.systemDefault(), defaultCellFormats(), defaultTextFormats());
    }

    /** {@code m/d/yy}, {@code m/d/yy h:mm}, {@code h:mm:ss}: Excel's built-in formats, shown in the reader's regional style. */
    public static Map<Kind, String> defaultCellFormats() {
        return Map.of(Kind.DATE, "m/d/yy", Kind.DATE_TIME, "m/d/yy h:mm", Kind.TIME, "h:mm:ss");
    }

    /** {@code 2026-03-01}, {@code 2026-03-01 14:30:00}, {@code 14:30:00}. */
    public static Map<Kind, DateTimeFormatter> defaultTextFormats() {
        return Map.of(Kind.DATE, DateTimeFormatter.ISO_LOCAL_DATE,
                Kind.DATE_TIME, DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss"),
                Kind.TIME, DateTimeFormatter.ofPattern("HH:mm:ss"));
    }

    /** Whether the workbook counts dates from 1904 (old Mac files) rather than 1900. */
    public void use1904(boolean use1904) {
        this.use1904 = use1904;
    }

    /** The kind of a date or time value, or {@code null} for anything else. */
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
     * The Excel date number for {@code value}, or {@code null} if it is not a date or time, or lies
     * before Excel's first date (1900, or 1904).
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

    /** {@code value} as text in this render's text format, or {@code null} if it is not a date or time. */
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
     * {@code value} as the local date, date-time or time it shows (instants in this render's zone), or {@code null}
     * if it is not a date or time. For text formats of one's own.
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

    /** Excel number format for {@code kind}, applied to a cell whose own format is General. */
    public String cellFormat(Kind kind) {
        return cellFormats.get(kind);
    }

    /**
     * Reads ISO text ({@code 2026-03-01}, {@code 2026-03-01T14:30}, {@code 2026-03-01 14:30:00},
     * {@code 2026-03-01T14:30:00+05:30}, {@code 14:30}) as a date value, for a date-formatted cell;
     * {@code null} if the text is not one.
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
                // try the next shape
            }
        }
        return null;
    }

    /** One derived cell style per template style and kind, so a column of dates adds one style, not one per row. */
    public short style(short baseStyle, Kind kind, Supplier<Short> create) {
        return styles.computeIfAbsent(((long) baseStyle << 8) | kind.ordinal(), key -> create.get());
    }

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

    private static LocalTime time(Object value) {
        return value instanceof java.sql.Time time ? time.toLocalTime() : (LocalTime) value;
    }
}
