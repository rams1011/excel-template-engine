package com.tx.template.csv;

import com.tx.template.data.TemplateData;
import com.tx.template.data.TemplateDates;

import java.math.BigDecimal;
import java.math.RoundingMode;
import java.text.DecimalFormat;
import java.text.DecimalFormatSymbols;
import java.time.DateTimeException;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.Arrays;
import java.util.Collection;
import java.util.Locale;
import java.util.regex.Pattern;
import java.util.stream.Collectors;

/** Turns values into the text of CSV fields. */
public final class CsvValues {

    /** A number's format: {@code 0}, {@code 00}, {@code 0.00}, {@code #,##0.00}, {@code 0.###}. */
    private static final Pattern NUMBER_FORMAT = Pattern.compile("[#,]*0+(\\.0*#*)?");
    /** Any date and time, to try a format on. */
    private static final LocalDateTime EXAMPLE = LocalDateTime.of(2026, 1, 2, 3, 4, 5);
    /** What a spreadsheet takes as the start of a formula. */
    private static final String FORMULA_START = "=+-@\t\r";
    private static final String NOT_A_FORMAT = "a format is only for numbers and dates";

    private CsvValues() {
    }

    /** Whether {@code format} is a number format such as {@code 0.00} or {@code #,##0.00}. */
    public static boolean isNumberFormat(String format) {
        return NUMBER_FORMAT.matcher(format).matches();
    }

    /**
     * Whether {@code format} is a Java date format such as {@code yyyy-MM-dd}.
     *
     * @param dateOnly the value is a date without a time, so a format with hours is not one for it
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
     * The text of a value: {@code null} is empty, a number never in scientific notation, a date with the format or
     * else with the render's text formats, a list's values joined with commas.
     *
     * @param format {@code null} for none
     * @throws IllegalArgumentException if the format does not suit the value, or the value can't be text
     */
    public static String text(Object value, String format, TemplateDates dates) {
        if (value == null) {
            return "";
        }
        if (value instanceof byte[]) {
            throw new IllegalArgumentException("the value is binary data, which a CSV file can't hold");
        }
        if (TemplateData.isList(value)) {
            Collection<?> values = value instanceof Object[] array ? Arrays.asList(array) : (Collection<?>) value;
            return values.stream().map(each -> text(each, format, dates)).collect(Collectors.joining(","));
        }
        if (value instanceof Number number) {
            return format == null ? number(number) : formatNumber(number, format);
        }
        if (TemplateDates.kind(value) != null) {
            return format == null ? dates.text(value) : formatDate(dates.local(value), format);
        }
        if (format != null) {
            throw new IllegalArgumentException(NOT_A_FORMAT);
        }
        return value.toString();
    }

    /** Whether a value is text, which a spreadsheet might take for a formula. */
    public static boolean isText(Object value) {
        if (value instanceof CharSequence) {
            return true;
        }
        if (value instanceof Collection<?> list) {
            return !list.isEmpty() && isText(list.iterator().next());
        }
        return value instanceof Object[] array && array.length > 0 && isText(array[0]);
    }

    /**
     * The field as it goes in the file: quoted if it holds the delimiter, a quote or a line break, with quotes
     * doubled (RFC 4180).
     *
     * @param protect a value starting like a formula gets a {@code '} first
     */
    public static String field(String text, char delimiter, boolean protect) {
        String safe = protect && !text.isEmpty() && FORMULA_START.indexOf(text.charAt(0)) >= 0 ? "'" + text : text;
        boolean quote = safe.indexOf(delimiter) >= 0 || safe.indexOf('"') >= 0 || safe.indexOf('\n') >= 0
                || safe.indexOf('\r') >= 0;
        return quote ? '"' + safe.replace("\"", "\"\"") + '"' : safe;
    }

    private static String number(Number number) {
        if (number instanceof BigDecimal decimal) {
            return decimal.toPlainString();
        }
        if (number instanceof Double || number instanceof Float) {
            double value = number.doubleValue();
            if (Double.isNaN(value) || Double.isInfinite(value)) {
                return String.valueOf(value);
            }
            BigDecimal decimal = number instanceof Float ? new BigDecimal(number.toString()) : BigDecimal.valueOf(value);
            return decimal.stripTrailingZeros().toPlainString();
        }
        return number.toString();
    }

    private static String formatNumber(Number number, String format) {
        if (!isNumberFormat(format)) {
            throw new IllegalArgumentException("'" + format + "' is not a number format such as 0.00 or #,##0.00");
        }
        DecimalFormat decimal = new DecimalFormat(format, DecimalFormatSymbols.getInstance(Locale.ROOT));
        decimal.setRoundingMode(RoundingMode.HALF_UP);
        return decimal.format(number);
    }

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
