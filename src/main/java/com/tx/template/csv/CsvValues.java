package com.tx.template.csv;

import com.tx.template.data.TemplateData;
import com.tx.template.data.TemplateDates;
import com.tx.template.data.ValueFormats;

import java.math.BigDecimal;
import java.util.Arrays;
import java.util.Collection;
import java.util.stream.Collectors;

/** Converts values to the text of CSV fields. */
public final class CsvValues {

    /** Characters a spreadsheet reads as the start of a formula. */
    private static final String FORMULA_START = "=+-@\t\r";

    private CsvValues() {
    }

    /**
     * Converts a value to field text. {@code null} is empty, numbers are never in scientific notation and a list's
     * values are joined with commas.
     *
     * @param value  the value; may be {@code null}
     * @param format number or date format, or {@code null} for none
     * @param dates  formats dates that have no format
     * @return the text
     * @throws IllegalArgumentException if the format does not suit the value, or the value cannot be text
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
        if (format != null) {
            return ValueFormats.format(value, format, dates);
        }
        if (value instanceof Number number) {
            return number(number);
        }
        String date = dates.text(value);
        return date != null ? date : value.toString();
    }

    /**
     * Tells whether a value is text, which a spreadsheet might read as a formula.
     *
     * @param value the value, or a list whose first item counts
     * @return {@code true} for text
     */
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
     * Writes text as a CSV field, quoted when it holds the delimiter, a quote or a line break (RFC 4180).
     *
     * @param text      the field's text
     * @param delimiter the character between fields
     * @param protect   {@code true} to put a {@code '} before text that starts like a formula
     * @return the field as written in the file
     */
    public static String field(String text, char delimiter, boolean protect) {
        String safe = protect && !text.isEmpty() && FORMULA_START.indexOf(text.charAt(0)) >= 0 ? "'" + text : text;
        boolean quote = safe.indexOf(delimiter) >= 0 || safe.indexOf('"') >= 0 || safe.indexOf('\n') >= 0
                || safe.indexOf('\r') >= 0;
        return quote ? '"' + safe.replace("\"", "\"\"") + '"' : safe;
    }

    /** Writes a number in full, never in scientific notation. */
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
}
