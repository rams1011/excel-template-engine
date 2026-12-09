package com.tx.excel.template.poi;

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
 * Infers how to write a Java value into an existing styled cell (text vs date vs numeric).
 * Used when the template cell already defines Excel number formats.
 */
public final class ExcelCellFormats {

    private ExcelCellFormats() {
    }

    public static boolean isText(CellStyle style) {
        if (style == null) {
            return false;
        }
        // Built-in "Text" format (@) — always stringify values.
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

    public static boolean isDate(CellStyle style) {
        if (style == null) {
            return false;
        }
        return DateUtil.isADateFormat(style.getDataFormat(), style.getDataFormatString());
    }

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

    /** {@link String#valueOf}, except decimals are written out in full ({@code 1000}, never {@code 1E+3}). */
    public static String plainText(Object value) {
        if (value instanceof BigDecimal decimal) {
            return decimal.toPlainString();
        }
        return String.valueOf(value);
    }

    /** Excel stores numbers with 15 significant digits; a longer whole-number part would be rounded. */
    private static final int EXCEL_DIGITS = 15;

    /**
     * True for an exact number (integer types, {@link BigInteger}, {@link BigDecimal}, or numeric text)
     * whose whole-number part has more than 15 digits: Excel cannot hold it as a number without changing
     * its digits ({@code 1234567890123456789} would become {@code 1234567890123456768}), so it is written as
     * text. Extra fractional digits are not counted; Excel rounds those the same way when you type them.
     */
    public static boolean exceedsExcelPrecision(Object value) {
        // Cheap cases first: this runs for every value written into a whole-cell placeholder.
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

    /** Only characters a number can contain, so names and addresses skip the (throwing) parse. */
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

    /** The number for a numeric-formatted cell, or {@code null} when {@code value} is not one. */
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

    /** Reads cell content for {@link com.tx.excel.template.factory.ExcelTemplateFactory} sample extraction. */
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
