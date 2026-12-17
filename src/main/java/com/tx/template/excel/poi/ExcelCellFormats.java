package com.tx.template.excel.poi;

import org.apache.poi.ss.usermodel.BuiltinFormats;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DateUtil;

import java.math.BigDecimal;
import java.math.BigInteger;
import java.math.RoundingMode;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.concurrent.atomic.AtomicLong;

/**
 * Decides how a value is written into a template cell from the cell's number format: as text, a date or a number.
 */
public final class ExcelCellFormats {

    private ExcelCellFormats() {
    }

    /**
     * Tells whether a cell style has Excel's Text format.
     *
     * @param style the cell's style; may be {@code null}
     * @return {@code true} for the Text format
     */
    public static boolean isText(CellStyle style) {
        if (style == null) {
            return false;
        }
        // 49 is Excel's built-in Text format (@).
        if (style.getDataFormat() == 49) {
            return true;
        }
        String format = style.getDataFormatString();
        if (format == null) {
            return false;
        }
        String trimmed = format.trim();
        return "@".equals(trimmed)
                || "text".equalsIgnoreCase(trimmed)
                || BuiltinFormats.getBuiltinFormat(49).equals(trimmed);
    }

    /**
     * Tells whether a cell style has a date or time format.
     *
     * @param style the cell's style; may be {@code null}
     * @return {@code true} for a date or time format
     */
    public static boolean isDate(CellStyle style) {
        if (style == null) {
            return false;
        }
        return DateUtil.isADateFormat(style.getDataFormat(), style.getDataFormatString());
    }

    /**
     * Tells whether a cell style has a number format other than General, Text or a date.
     *
     * @param style the cell's style; may be {@code null}
     * @return {@code true} for a number format
     */
    public static boolean isNumeric(CellStyle style) {
        if (style == null || isText(style) || isDate(style)) {
            return false;
        }
        String format = style.getDataFormatString();
        if (format == null || "General".equalsIgnoreCase(format)) {
            return false;
        }
        return format.contains("0") || format.contains("#");
    }

    /**
     * Converts a value to text, writing decimals in full ({@code 1000}, never {@code 1E+3}).
     *
     * @param value the value; may be {@code null}
     * @return the value as text
     */
    public static String plainText(Object value) {
        if (value instanceof BigDecimal decimal) {
            return decimal.toPlainString();
        }
        return String.valueOf(value);
    }

    /** Excel keeps 15 significant digits; a longer whole-number part would be rounded. */
    private static final int EXCEL_DIGITS = 15;

    /**
     * Tells whether an exact number has more whole-number digits than Excel can keep, so it must be written as text.
     * Fraction digits are not counted.
     *
     * @param value an integer, {@link BigInteger}, {@link BigDecimal} or numeric text; other values return false
     * @return {@code true} when the whole-number part has more than 15 digits
     */
    public static boolean exceedsExcelPrecision(Object value) {
        // Cheap cases first: this runs for every value written to a cell.
        if (value instanceof Integer || value instanceof Short || value instanceof Byte
                || value instanceof AtomicInteger) {
            return false;
        }
        if (value instanceof Long || value instanceof AtomicLong) {
            long number = ((Number) value).longValue();
            return number >= FIRST_16_DIGIT || number <= -FIRST_16_DIGIT;
        }
        BigDecimal exact = null;
        if (value instanceof BigDecimal decimal) {
            exact = decimal;
        } else if (value instanceof BigInteger integer) {
            exact = new BigDecimal(integer);
        } else if (value instanceof String text && text.length() > EXCEL_DIGITS && looksNumeric(text)) {
            exact = parseNumber(text);
        }
        if (exact == null) {
            return false;
        }
        BigDecimal whole = exact.abs().setScale(0, RoundingMode.DOWN);
        return whole.signum() != 0 && whole.precision() > EXCEL_DIGITS;
    }

    private static final long FIRST_16_DIGIT = 1_000_000_000_000_000L;

    /** Tells whether text has only characters a number can have, so other text skips the slower parse. */
    private static boolean looksNumeric(String text) {
        for (int i = 0; i < text.length(); i++) {
            char c = text.charAt(i);
            if ((c < '0' || c > '9') && c != '.' && c != ',' && c != '-' && c != '+' && c != '$' && c != ' '
                    && c != 'E' && c != 'e') {
                return false;
            }
        }
        return true;
    }

    /**
     * Converts a value to a number for a cell with a number format.
     *
     * @param value a number or numeric text, which may have {@code $} and thousands separators
     * @return the number, or {@code null} when the value is not a number
     */
    public static Double toNumber(Object value) {
        if (value instanceof Number number) {
            return number.doubleValue();
        }
        if (value instanceof String text) {
            BigDecimal number = parseNumber(text);
            return number == null ? null : number.doubleValue();
        }
        return null;
    }

    /** Parses numeric text without {@code $} and commas; returns {@code null} when it is not a number. */
    private static BigDecimal parseNumber(String text) {
        String cleaned = text.trim().replace("$", "").replace(",", "");
        if (cleaned.isEmpty()) {
            return null;
        }
        try {
            return new BigDecimal(cleaned);
        } catch (NumberFormatException notANumber) {
            return null;
        }
    }

    /**
     * Reads a cell's value as a Java value, for {@link com.tx.template.excel.factory.ExcelTemplateFactory}.
     *
     * @param cell the cell; may be {@code null}
     * @return text, a boolean, a date, a number, the formula text, or {@code null} for a blank cell
     */
    public static Object readTyped(Cell cell) {
        if (cell == null) {
            return null;
        }
        CellStyle style = cell.getCellStyle();
        return switch (cell.getCellType()) {
            case STRING -> cell.getStringCellValue();
            case BOOLEAN -> cell.getBooleanCellValue();
            case NUMERIC -> {
                if (DateUtil.isCellDateFormatted(cell) || isDate(style)) {
                    yield cell.getDateCellValue();
                }
                yield cell.getNumericCellValue();
            }
            case FORMULA -> cell.getCellFormula();
            default -> null;
        };
    }
}
