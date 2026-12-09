package com.tx.excel.template.poi;

import com.tx.excel.template.data.ExcelTemplateData;
import com.tx.excel.template.data.TemplateDates;
import com.tx.excel.template.exception.ExcelTemplateException;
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
 * Low-level cell and string substitution. When a cell contains exactly one placeholder, typed values
 * are written to match the cell's existing format; mixed text uses string replacement only.
 */
public final class PlaceholderRenderer {

    private static final Pattern PLACEHOLDER = Pattern.compile(
            "\\{\\{\\s*((?:@root\\.)?[A-Za-z_][A-Za-z0-9_]*(?:\\.[A-Za-z_][A-Za-z0-9_]*)*)\\s*}}");

    private PlaceholderRenderer() {
    }

    static Matcher placeholders(String text) {
        return PLACEHOLDER.matcher(text);
    }

    /**
     * Fills the placeholders in a formula's text with Excel literals, so data can never add formula code
     * (see {@link FormulaPlaceholders}).
     */
    public static String fillFormula(String formula, ExcelTemplateData data) {
        if (formula == null || !formula.contains("{{")) {
            return formula;
        }
        return FormulaPlaceholders.fill(formula, data);
    }

    public static void fillRow(Row row, ExcelTemplateData data) {
        if (row == null) {
            return;
        }
        for (Cell cell : row) {
            fillCell(cell, data);
        }
    }

    /**
     * The list key of a one-row table prototype: the root key of the first placeholder in the row that
     * names a list in {@code data} ({@code {{items.name}}} gives {@code items}), or {@code null}.
     */
    public static String listKey(Row row, ExcelTemplateData data) {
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

    /** Inline substitution for cells with text around placeholders; lists render as empty. */
    public static String replace(String text, ExcelTemplateData data) {
        return replace(text, data, UnaryOperator.identity());
    }

    /**
     * Substitution for Excel print header and footer text. A single {@code &} there starts a code
     * ({@code &P} page number, {@code &R} right section, ...), so every {@code &} in an inserted value is
     * doubled to print as a literal ampersand. The template's own codes are left as they are.
     */
    public static String replaceInHeaderFooter(String text, ExcelTemplateData data) {
        return replace(text, data, value -> value.replace("&", "&&"));
    }

    private static String replace(String text, ExcelTemplateData data, UnaryOperator<String> escape) {
        if (text == null || text.isEmpty() || !text.contains("{{")) {
            return text;
        }
        Matcher matcher = PLACEHOLDER.matcher(text);
        StringBuilder out = new StringBuilder();
        while (matcher.find()) {
            Object value = data.get(matcher.group(1));
            String replacement = text(value, data.dates());
            matcher.appendReplacement(out, Matcher.quoteReplacement(escape.apply(replacement)));
        }
        matcher.appendTail(out);
        return out.toString();
    }

    /**
     * Text used to find placeholders: a text cell's text, or a formula cell's formula (not its value) so
     * {@code {{…}}} inside formulas can be rewritten before Excel recalculates. Numbers, booleans, errors
     * and blanks cannot hold a placeholder and give {@code null}. Nothing here formats values, so it is
     * safe to call from any number of threads.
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

    private static void fillCell(Cell cell, ExcelTemplateData data) {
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
     * Writes template {@code text} into {@code cell}, which already carries the template's style. Text
     * without placeholders is left alone; a whole-cell placeholder is written as a typed value matching
     * the cell's format; mixed text is replaced as a string.
     */
    public static void fillText(Cell cell, String text, ExcelTemplateData data) {
        if (text == null || !text.contains("{{")) {
            return;
        }
        // Whole-cell placeholder → preserve number/date format from the template cell.
        Matcher single = PLACEHOLDER.matcher(text);
        if (single.matches()) {
            writeValue(cell, data.get(single.group(1)), data.dates());
            return;
        }
        cell.setCellValue(replace(text, data));
    }

    /** The error for a template formula that is not valid once its placeholders are filled. */
    public static ExcelTemplateException invalidFormula(String sheet, int row, int column, String formula,
                                                        RuntimeException cause) {
        return new ExcelTemplateException("Formula in " + sheet + "!" + new CellReference(row, column).formatAsString(false)
                + " is not valid once its placeholders are filled: =" + formula
                + " (placeholders become values: numbers, TRUE/FALSE, dates or quoted text, never references)",
                cause);
    }

    /** A value as text: dates in the render's text format, decimals in full, lists and nulls empty. */
    static String text(Object value, TemplateDates dates) {
        if (value == null || ExcelTemplateData.isList(value)) {
            return "";
        }
        String date = dates.text(value);
        return date != null ? date : ExcelCellFormats.plainText(value);
    }

    /** Writes a whole-cell placeholder's value as the type the template cell's format asks for. */
    private static void writeValue(Cell cell, Object value, TemplateDates dates) {
        CellStyle style = cell.getCellStyle();
        if (value == null || ExcelTemplateData.isList(value)) {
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

    /** {@code style} with the render's date format for {@code kind}; made once per style and kind. */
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
