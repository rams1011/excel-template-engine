package com.tx.template.excel.poi;

import com.tx.template.data.TemplateData;
import com.tx.template.data.TemplateDates;
import com.tx.template.data.ValueFormats;
import com.tx.template.exception.TemplateException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellReference;

import java.util.function.UnaryOperator;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Fills placeholders in cells and text. A cell that is exactly one placeholder gets a typed value that suits the
 * cell's format; text around placeholders is filled as a string. A placeholder with a format, such as
 * {@code {{AMOUNT:#,##0.00}}}, always becomes text in that format.
 */
public final class PlaceholderRenderer {

    private static final Pattern PLACEHOLDER = Pattern.compile(
            "\\{\\{\\s*((?:@root\\.)?[A-Za-z_][A-Za-z0-9_]*(?:\\.[A-Za-z_][A-Za-z0-9_]*)*)\\s*(?::([^{}]*))?}}");

    private PlaceholderRenderer() {
    }

    /** Returns a matcher that finds the placeholders in text: group 1 is the path, {@link #format} the format. */
    static Matcher placeholders(String text) {
        return PLACEHOLDER.matcher(text);
    }

    /** Returns the format of the placeholder a matcher found, or {@code null} for none. */
    static String format(Matcher placeholder) {
        String format = placeholder.group(2);
        return format == null ? null : format.strip();
    }

    /**
     * Fills the placeholders in a formula with literals, so data never becomes formula code.
     *
     * @param formula formula text; may be {@code null}
     * @param data    the values
     * @return the filled formula text
     */
    public static String fillFormula(String formula, TemplateData data) {
        if (formula == null || !formula.contains("{{")) {
            return formula;
        }
        return FormulaPlaceholders.fill(formula, data);
    }

    /**
     * Fills the placeholders in every cell of a row.
     *
     * @param row  the row; may be {@code null}
     * @param data the values
     * @throws TemplateException if a filled formula is not valid
     */
    public static void fillRow(Row row, TemplateData data) {
        if (row == null) {
            return;
        }
        for (Cell cell : row) {
            fillCell(cell, data);
        }
    }

    /**
     * Finds the list a row repeats for: the first placeholder in the row that names a list's field.
     *
     * @param row  the row; may be {@code null}
     * @param data the values
     * @return the list's key, such as {@code dwp} for {@code {{dwp.COMPANY_CD}}}, or {@code null} for none
     */
    public static String listKey(Row row, TemplateData data) {
        if (row == null) {
            return null;
        }
        for (Cell cell : row) {
            String text = cellText(cell);
            if (text == null || !text.contains("{{")) {
                continue;
            }
            Matcher matcher = PLACEHOLDER.matcher(text);
            while (matcher.find()) {
                String key = data.tableKey(matcher.group(1));
                if (key != null) {
                    return key;
                }
            }
        }
        return null;
    }

    /**
     * Fills the placeholders in text. Lists become empty text.
     *
     * @param text the text; may be {@code null}
     * @param data the values
     * @return the filled text
     */
    public static String replace(String text, TemplateData data) {
        return replace(text, data, UnaryOperator.identity());
    }

    /**
     * Fills the placeholders in print header or footer text. Each {@code &} in a value is doubled, because a
     * single {@code &} starts a code there, such as {@code &P} for the page number.
     *
     * @param text the header or footer text; may be {@code null}
     * @param data the values
     * @return the filled text
     */
    public static String replaceInHeaderFooter(String text, TemplateData data) {
        return replace(text, data, value -> value.replace("&", "&&"));
    }

    /** Fills the placeholders in text, escaping each value first. */
    private static String replace(String text, TemplateData data, UnaryOperator<String> escape) {
        if (text == null || text.isEmpty() || !text.contains("{{")) {
            return text;
        }
        Matcher matcher = PLACEHOLDER.matcher(text);
        StringBuilder out = new StringBuilder();
        while (matcher.find()) {
            Object value = data.get(matcher.group(1));
            String replacement = text(value, matcher.group(1), format(matcher), data);
            matcher.appendReplacement(out, Matcher.quoteReplacement(escape.apply(replacement)));
        }
        matcher.appendTail(out);
        return out.toString();
    }

    /**
     * Returns the text of a cell that can hold placeholders. Safe to call from several threads.
     *
     * @param cell the cell; may be {@code null}
     * @return a text cell's text, a formula cell's formula, or {@code null} for other cells
     */
    public static String cellText(Cell cell) {
        if (cell == null) {
            return null;
        }
        return switch (cell.getCellType()) {
            case FORMULA -> cell.getCellFormula();
            case STRING -> cell.getStringCellValue();
            default -> null;
        };
    }

    /** Fills the placeholders in a text or formula cell. */
    private static void fillCell(Cell cell, TemplateData data) {
        if (cell == null) {
            return;
        }
        String text = cellText(cell);
        if (text == null || !text.contains("{{")) {
            return;
        }
        data.at(cell.getRowIndex(), cell.getColumnIndex());
        if (cell.getCellType() == CellType.FORMULA) {
            String filled = fillFormula(text, data);
            try {
                cell.setCellFormula(filled);
            } catch (RuntimeException invalid) {
                throw invalidFormula(cell.getSheet().getSheetName(), cell.getRowIndex(), cell.getColumnIndex(),
                        text, invalid);
            }
            return;
        }
        fillText(cell, text, data);
    }

    /**
     * Writes a template cell's text, filled, into a cell that has the template's style. A cell that is exactly one
     * placeholder gets a typed value that suits its format.
     *
     * @param cell the cell to write
     * @param text the template cell's text; text without placeholders is left alone
     * @param data the values
     */
    public static void fillText(Cell cell, String text, TemplateData data) {
        if (text == null || !text.contains("{{")) {
            return;
        }
        // A whole-cell placeholder keeps the cell's number or date format.
        Matcher single = PLACEHOLDER.matcher(text);
        if (single.matches()) {
            Object value = data.get(single.group(1));
            String format = format(single);
            if (format == null) {
                writeValue(cell, value, data.dates());
            } else if (value == null || TemplateData.isList(value)) {
                cell.setBlank();
            } else {
                cell.setCellValue(text(value, single.group(1), format, data));
            }
            return;
        }
        cell.setCellValue(replace(text, data));
    }

    /**
     * Creates the error for a formula that is not valid once its placeholders are filled.
     *
     * @param sheet   the sheet's name
     * @param row     zero-based row of the formula
     * @param column  zero-based column of the formula
     * @param formula the template formula
     * @param cause   POI's parse error
     * @return the exception to throw
     */
    public static TemplateException invalidFormula(String sheet, int row, int column, String formula,
                                                        RuntimeException cause) {
        return new TemplateException("Formula in " + sheet + "!" + new CellReference(row, column).formatAsString(false)
                + " is not valid once its placeholders are filled: =" + formula
                + " (placeholders become values: numbers, TRUE/FALSE, dates or quoted text, never references)",
                cause);
    }

    /**
     * Converts a placeholder's value to text: with its format, or as {@link #text(Object, TemplateDates)} does.
     *
     * @param value  the value; may be {@code null}
     * @param path   the placeholder's path, for messages
     * @param format the placeholder's format, or {@code null} for none
     * @param data   the data, which knows the place being filled
     * @return the text
     * @throws TemplateException if the value is neither a number nor a date, or the format does not suit it
     */
    static String text(Object value, String path, String format, TemplateData data) {
        if (format == null || value == null || TemplateData.isList(value)) {
            return text(value, data.dates());
        }
        try {
            return ValueFormats.format(value, format, data.dates());
        } catch (IllegalArgumentException unsuitable) {
            throw new TemplateException(data.where() + ", {{" + path + ":" + format + "}}: " + unsuitable.getMessage());
        }
    }

    /** Converts a value to text: dates in the render's text format, decimals in full, lists and nulls empty. */
    static String text(Object value, TemplateDates dates) {
        if (value == null || TemplateData.isList(value)) {
            return "";
        }
        String date = dates.text(value);
        return date != null ? date : ExcelCellFormats.plainText(value);
    }

    /** Writes a whole-cell placeholder's value as the type the template cell's format asks for. */
    private static void writeValue(Cell cell, Object value, TemplateDates dates) {
        CellStyle style = cell.getCellStyle();
        if (value == null || TemplateData.isList(value)) {
            cell.setBlank();
            return;
        }
        if (ExcelCellFormats.exceedsExcelPrecision(value)) {
            // An ID or amount Excel would round: keep every digit as text.
            cell.setCellValue(ExcelCellFormats.plainText(value));
            return;
        }
        if (ExcelCellFormats.isText(style)) {
            cell.setCellValue(text(value, dates));
            return;
        }
        if (ExcelCellFormats.isDate(style)) {
            // A date cell takes a date value, ISO text such as 2026-03-01, or an Excel date number.
            Object date = value instanceof String string ? TemplateDates.parse(string) : value;
            Double serial = date instanceof Number number ? Double.valueOf(number.doubleValue()) : dates.serial(date);
            if (serial != null) {
                cell.setCellValue(serial);
            } else {
                cell.setCellValue(text(value, dates));
            }
            return;
        }
        TemplateDates.Kind kind = TemplateDates.kind(value);
        if (kind != null) {
            Double serial = dates.serial(value);
            if (serial == null) {
                // Before Excel's first date: only text can show it.
                cell.setCellValue(dates.text(value));
                return;
            }
            cell.setCellValue(serial);
            if (style.getDataFormat() == 0) {
                // General would show a bare number such as 46082: give the cell a date format.
                cell.setCellStyle(dateStyle(cell, style, kind, dates));
            }
            return;
        }
        if (ExcelCellFormats.isNumeric(style)) {
            Double number = ExcelCellFormats.toNumber(value);
            if (number != null) {
                cell.setCellValue(number);
                return;
            }
        }
        if (value instanceof Number number) {
            cell.setCellValue(number.doubleValue());
            return;
        }
        if (value instanceof Boolean flag) {
            cell.setCellValue(flag);
            return;
        }
        cell.setCellValue(String.valueOf(value));
    }

    /** Returns the style with the render's date format, made once per style and kind of date. */
    private static CellStyle dateStyle(Cell cell, CellStyle style, TemplateDates.Kind kind, TemplateDates dates) {
        Workbook workbook = cell.getSheet().getWorkbook();
        short index = dates.style(style.getIndex(), kind, () -> {
            CellStyle dated = workbook.createCellStyle();
            dated.cloneStyleFrom(style);
            dated.setDataFormat(workbook.createDataFormat().getFormat(dates.cellFormat(kind)));
            return dated.getIndex();
        });
        return workbook.getCellStyleAt(index);
    }
}
