package com.tx.excel.template.poi;

import com.tx.excel.template.data.ExcelTemplateData;
import com.tx.excel.template.data.TemplateDates;

import java.math.BigDecimal;
import java.math.BigInteger;
import java.util.regex.Matcher;

/**
 * Fills {@code {{…}}} placeholders inside a formula so that data can only ever become a value, never
 * formula code. A placeholder outside quotes becomes a literal: numbers as numbers, booleans as
 * {@code TRUE}/{@code FALSE}, dates as Excel date numbers, everything else as a quoted text literal (so a
 * value such as {@code 1)+HYPERLINK("http://x")} stays text). A placeholder inside a text literal
 * ({@code ="Dear {{name}}"}) or a quoted sheet name has its quotes escaped.
 */
final class FormulaPlaceholders {

    /** Excel's longest text literal in a formula; longer text is joined from pieces. */
    private static final int MAX_LITERAL = 255;

    private FormulaPlaceholders() {
    }

    static String fill(String formula, ExcelTemplateData data) {
        Matcher matcher = PlaceholderRenderer.placeholders(formula);
        StringBuilder out = new StringBuilder();
        char quote = 0; // '"' inside a text literal, '\'' inside a quoted sheet name, 0 outside
        int scanned = 0;
        int copied = 0;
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
            out.append(formula, copied, matcher.start());
            copied = matcher.end();
            Object value = data.get(matcher.group(1));
            if (quote == 0) {
                out.append(literal(value, data.dates()));
            } else {
                String q = String.valueOf(quote);
                out.append(PlaceholderRenderer.text(value, data.dates()).replace(q, q + q));
            }
        }
        out.append(formula, copied, formula.length());
        return out.toString();
    }

    static String literal(Object value, TemplateDates dates) {
        if (value == null || ExcelTemplateData.isList(value)) {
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
        // In brackets, a negative number keeps its meaning next to any operator ({@code 2^(-1)}).
        return digits.startsWith("-") ? "(" + digits + ")" : digits;
    }

    /**
     * A text literal, always in brackets: two placeholders written side by side then fail to parse
     * instead of merging into one string ({@code "a""b"} would read as {@code a"b}).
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
