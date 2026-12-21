package com.tx.template.data;

import java.math.RoundingMode;
import java.text.DecimalFormat;
import java.text.DecimalFormatSymbols;
import java.time.DateTimeException;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.Locale;
import java.util.regex.Pattern;

/**
 * Formats a placeholder's value with its own format, as in {@code {{AMOUNT:#,##0.00}}} or {@code {{DUE:dd/MM/yyyy}}}.
 * Number formats are fixed patterns such as {@code 0.00}; date formats are Java patterns.
 */
public final class ValueFormats {

    /** Number formats such as {@code 0}, {@code 0.00}, {@code #,##0.00}, {@code 0.###} and {@code $#,##0.00}. */
    private static final Pattern NUMBER_FORMAT = Pattern.compile("\\$?[#,]*0+(\\.0*#*)?");
    /** A sample date and time to try a format on. */
    private static final LocalDateTime EXAMPLE = LocalDateTime.of(2026, 1, 2, 3, 4, 5);
    private static final String NOT_A_FORMAT = "a format is only for numbers and dates";

    private ValueFormats() {
    }

    /**
     * Tells whether a format is a number format.
     *
     * @param format the format, such as {@code 0.00} or {@code #,##0.00}
     * @return {@code true} for a number format
     */
    public static boolean isNumberFormat(String format) {
        return NUMBER_FORMAT.matcher(format).matches();
    }

    /**
     * Tells whether a format is a Java date format.
     *
     * @param format   the format, such as {@code yyyy-MM-dd}
     * @param dateOnly {@code true} when the value has no time, so a format with hours does not suit it
     * @return {@code true} for a date format that suits the value
     */
    public static boolean isDateFormat(String format, boolean dateOnly) {
        if (format.chars().noneMatch(Character::isLetter)) {
            return false;
        }
        try {
            DateTimeFormatter.ofPattern(format).format(dateOnly ? EXAMPLE.toLocalDate() : EXAMPLE);
            return true;
        } catch (RuntimeException invalid) {
            return false;
        }
    }

    /**
     * Tells whether a format is a number format or a date format.
     *
     * @param format the format
     * @return {@code true} if a placeholder may use it
     */
    public static boolean isFormat(String format) {
        return isNumberFormat(format) || isDateFormat(format, false);
    }

    /**
     * Returns the message for a format that is neither a number format nor a date format.
     *
     * @param format the format
     * @return the message
     */
    public static String notAFormat(String format) {
        return "'" + format + "' is neither a number format such as 0.00 nor a date format such as yyyy-MM-dd";
    }

    /**
     * Formats a number or a date.
     *
     * @param value  the value, not {@code null}
     * @param format the number or date format
     * @param dates  converts instants to the render's time zone
     * @return the text
     * @throws IllegalArgumentException if the value is neither a number nor a date, or the format does not suit it
     */
    public static String format(Object value, String format, TemplateDates dates) {
        if (value instanceof Number number) {
            return formatNumber(number, format);
        }
        if (TemplateDates.kind(value) != null) {
            return formatDate(dates.local(value), format);
        }
        throw new IllegalArgumentException(NOT_A_FORMAT);
    }

    /** Formats a number with a number format, rounding half up. */
    private static String formatNumber(Number number, String format) {
        if (!isNumberFormat(format)) {
            throw new IllegalArgumentException("'" + format + "' is not a number format such as 0.00 or #,##0.00");
        }
        DecimalFormat decimal = new DecimalFormat(format, DecimalFormatSymbols.getInstance(Locale.ROOT));
        decimal.setRoundingMode(RoundingMode.HALF_UP);
        return decimal.format(number);
    }

    /** Formats a date with a Java date format. */
    private static String formatDate(java.time.temporal.Temporal value, String format) {
        if (isNumberFormat(format)) {
            throw new IllegalArgumentException("'" + format + "' is a number format, but the value is a date");
        }
        try {
            return DateTimeFormatter.ofPattern(format).format(value);
        } catch (DateTimeException | IllegalArgumentException invalid) {
            throw new IllegalArgumentException("'" + format + "' is not a format for this date: " + invalid.getMessage());
        }
    }
}
