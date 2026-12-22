package com.tx.template.excel.poi;

import com.tx.template.data.TemplateData;
import com.tx.template.data.TemplateDates;
import com.tx.template.data.TemplateSyntax;
import com.tx.template.exception.TemplateSyntaxException;

import java.math.BigDecimal;
import java.math.BigInteger;
import java.util.ArrayList;
import java.util.List;
import java.util.regex.Matcher;

/**
 * Fills placeholders inside a formula so that data always becomes a value and never formula code.
 * Outside quotes a value becomes a literal; inside a text literal or quoted sheet name its quotes are escaped.
 */
final class FormulaPlaceholders {

    /** Excel's longest text literal in a formula; longer text is joined from pieces. */
    private static final int MAX_LITERAL = 255;

    private FormulaPlaceholders() {
    }

    /**
     * A placeholder in a formula.
     *
     * @param start  where it starts in the formula
     * @param end    where it ends
     * @param path   its data path
     * @param format its format, or {@code null} for none
     * @param quote  {@code "} inside a text literal, {@code '} inside a quoted sheet name, 0 outside quotes
     */
    record Found(int start, int end, String path, String format, char quote) {

        /** Returns the placeholder as written, such as {@code {{AMOUNT:0.00}}}. */
        String text() {
            return "{{" + path + (format == null ? "" : ":" + format) + "}}";
        }
    }

    /**
     * Finds the placeholders in a formula, each with the quotes it is in.
     *
     * @param formula formula text
     * @return the placeholders in order
     */
    static List<Found> find(String formula) {
        Matcher matcher = TemplateSyntax.placeholders(formula);
        List<Found> found = new ArrayList<>();
        char quote = 0; // '"' inside a text literal, '\'' inside a quoted sheet name, 0 outside
        int scanned = 0;
        while (matcher.find()) {
            for (; scanned < matcher.start(); scanned++) {
                char c = formula.charAt(scanned);
                if (quote == 0 && (c == '"' || c == '\'')) {
                    quote = c;
                } else if (c == quote) {
                    // A doubled quote closes and reopens, which leaves the state right.
                    quote = 0;
                }
            }
            scanned = matcher.end();
            found.add(new Found(matcher.start(), matcher.end(), matcher.group(1), PlaceholderRenderer.format(matcher), quote));
        }
        return found;
    }

    /**
     * Returns the mistake of a formatted placeholder outside quotes, where its text would replace a value.
     *
     * @param placeholder the placeholder
     * @return the mistake
     */
    static String formatOutsideQuotes(Found placeholder) {
        return placeholder.text() + " has a format but is outside quotes in a formula, where a format would make the value"
                + " text; put it inside quotes, as in \"" + placeholder.text() + "\", or leave the format out";
    }

    /**
     * Replaces every placeholder in a formula with its value.
     *
     * @param formula formula text with placeholders
     * @param data    the values
     * @return the formula with values in place of placeholders
     * @throws TemplateSyntaxException if a placeholder with a format is outside quotes
     */
    static String fill(String formula, TemplateData data) {
        StringBuilder out = new StringBuilder();
        int copied = 0;
        for (Found placeholder : find(formula)) {
            out.append(formula, copied, placeholder.start());
            copied = placeholder.end();
            Object value = data.get(placeholder.path());
            if (placeholder.quote() == 0) {
                if (placeholder.format() != null) {
                    throw new TemplateSyntaxException(data.where() + ": " + formatOutsideQuotes(placeholder));
                }
                out.append(literal(value, data.dates()));
            } else {
                String q = String.valueOf(placeholder.quote());
                out.append(PlaceholderRenderer.text(value, placeholder.path(), placeholder.format(), data).replace(q, q + q));
            }
        }
        out.append(formula, copied, formula.length());
        return out.toString();
    }

    /**
     * Writes a value as a formula literal: a number, {@code TRUE} or {@code FALSE}, a date number or quoted text.
     *
     * @param value the value; may be {@code null}
     * @param dates converts dates to Excel date numbers
     * @return the literal
     */
    static String literal(Object value, TemplateDates dates) {
        if (value == null || TemplateData.isList(value)) {
            return "(\"\")";
        }
        if (value instanceof Boolean flag) {
            return flag ? "TRUE" : "FALSE";
        }
        if (value instanceof Number number) {
            return number(number);
        }
        Double date = dates.serial(value);
        if (date != null) {
            return number(date);
        }
        return quoted(PlaceholderRenderer.text(value, dates));
    }

    /** Writes a number as a literal; a negative number is put in brackets. */
    private static String number(Number number) {
        String digits;
        if (number instanceof Double || number instanceof Float) {
            double d = number.doubleValue();
            if (Double.isNaN(d) || Double.isInfinite(d)) {
                return "#NUM!";
            }
            digits = BigDecimal.valueOf(d).stripTrailingZeros().toPlainString();
        } else if (number instanceof BigDecimal decimal) {
            digits = decimal.toPlainString();
        } else if (number instanceof BigInteger || number instanceof Long || number instanceof Integer
                || number instanceof Short || number instanceof Byte) {
            digits = number.toString();
        } else {
            digits = BigDecimal.valueOf(number.doubleValue()).stripTrailingZeros().toPlainString();
        }
        // Brackets keep a negative number's meaning next to any operator, as in 2^(-1).
        return digits.startsWith("-") ? "(" + digits + ")" : digits;
    }

    /**
     * Writes text as a quoted literal in brackets, so two placeholders side by side cannot merge into one string.
     */
    private static String quoted(String text) {
        StringBuilder out = new StringBuilder("(");
        for (int i = 0; i == 0 || i < text.length(); i += MAX_LITERAL) {
            if (i > 0) {
                out.append('&');
            }
            String part = text.substring(i, Math.min(text.length(), i + MAX_LITERAL));
            out.append('"').append(part.replace("\"", "\"\"")).append('"');
        }
        return out.append(')').toString();
    }
}
