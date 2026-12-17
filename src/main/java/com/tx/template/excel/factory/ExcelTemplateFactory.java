package com.tx.template.excel.factory;

import com.tx.template.exception.TemplateException;
import com.tx.template.io.AtomicFiles;
import com.tx.template.excel.poi.ExcelCellFormats;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * Turns a filled sample workbook into an .xlsx template, and reads the sample's values as template data.
 */
public final class ExcelTemplateFactory {

    private ExcelTemplateFactory() {
    }

    /**
     * Writes a template file from a sample file. The template file changes only when this succeeds.
     *
     * @param sample   the filled sample workbook
     * @param template file to write; may be the sample itself
     * @param layout   which cells hold values and where the table is
     * @throws TemplateException if a file cannot be read or written
     */
    public static void writeTemplate(Path sample, Path template, ExcelTemplateLayout layout) {
        try {
            AtomicFiles.write(template, out -> {
                try (InputStream in = Files.newInputStream(sample)) {
                    writeTemplate(in, out, layout);
                }
            });
        } catch (IOException exception) {
            throw new TemplateException("Failed to write Excel template from " + sample, exception);
        }
    }

    /**
     * Writes a template from a sample workbook, using its first sheet.
     *
     * @param sample   the filled sample workbook
     * @param template stream the template is written to
     * @param layout   which cells hold values and where the table is
     * @throws TemplateException if the sample cannot be read or the template cannot be written
     */
    public static void writeTemplate(InputStream sample, OutputStream template, ExcelTemplateLayout layout) {
        try (Workbook workbook = WorkbookFactory.create(sample)) {
            Sheet sheet = workbook.getSheetAt(0);
            applyPlaceholders(sheet, layout);
            trimTableRows(sheet, layout.firstDataRow());
            workbook.write(template);
        } catch (IOException exception) {
            throw new TemplateException("Failed to write Excel template", exception);
        }
    }

    /**
     * Reads a sample file's values as template data.
     *
     * @param sample the filled sample workbook
     * @param layout which cells hold values and where the table is
     * @return the single values by key, and the table's rows under the table key
     * @throws TemplateException if the file cannot be read
     */
    public static Map<String, Object> extractData(Path sample, ExcelTemplateLayout layout) {
        try (InputStream in = Files.newInputStream(sample)) {
            return extractData(in, layout);
        } catch (IOException exception) {
            throw new TemplateException("Failed to read Excel sample: " + sample, exception);
        }
    }

    /**
     * Reads a sample workbook's values as template data, from its first sheet.
     *
     * @param sample the filled sample workbook
     * @param layout which cells hold values and where the table is
     * @return the single values by key, and the table's rows under the table key
     * @throws TemplateException if the workbook cannot be read
     */
    public static Map<String, Object> extractData(InputStream sample, ExcelTemplateLayout layout) {
        try (Workbook workbook = WorkbookFactory.create(sample)) {
            Sheet sheet = workbook.getSheetAt(0);
            Map<String, Object> data = new LinkedHashMap<>();
            for (ExcelTemplateLayout.HeaderCell header : layout.headers()) {
                data.put(header.key(), cellText(sheet, header.row(), header.column()));
            }
            if (layout.firstDataRow() >= 0) {
                data.put(layout.tableKey(), extractRows(sheet, layout));
            }
            return data;
        } catch (IOException exception) {
            throw new TemplateException("Failed to extract Excel sample data", exception);
        }
    }

    /**
     * Returns the field names for a table's columns, from their labels.
     *
     * @param sheet     the sample sheet
     * @param headerRow zero-based row with the column labels
     * @return one camelCase name per column, left to right
     */
    static List<String> columnKeys(Sheet sheet, int headerRow) {
        Row row = sheet.getRow(headerRow);
        List<String> keys = new ArrayList<>();
        if (row == null) {
            return keys;
        }
        for (int c = 0; c < row.getLastCellNum(); c++) {
            keys.add(columnKey(cellText(sheet, headerRow, c)));
        }
        return keys;
    }

    /**
     * Turns a column label into a camelCase field name.
     *
     * @param header the label, such as {@code "Written Premium"}
     * @return the field name, such as {@code writtenPremium}, or {@code column} for an empty label
     */
    static String columnKey(String header) {
        String cleaned = header == null ? "" : header.replaceAll("[^A-Za-z0-9]+", " ").trim();
        if (cleaned.isEmpty()) {
            return "column";
        }
        String[] parts = cleaned.split("\\s+");
        StringBuilder key = new StringBuilder(parts[0].toLowerCase());
        for (int i = 1; i < parts.length; i++) {
            String part = parts[i];
            key.append(Character.toUpperCase(part.charAt(0)));
            if (part.length() > 1) {
                key.append(part.substring(1));
            }
        }
        return key.toString();
    }

    /** Replaces the marked cells and the first table row with placeholders. */
    private static void applyPlaceholders(Sheet sheet, ExcelTemplateLayout layout) {
        for (ExcelTemplateLayout.HeaderCell header : layout.headers()) {
            setTextKeepStyle(sheet, header.row(), header.column(), "{{" + header.key() + "}}");
        }
        if (layout.firstDataRow() < 0) {
            return;
        }
        List<String> keys = columnKeys(sheet, layout.columnHeaderRow());
        Row data = sheet.getRow(layout.firstDataRow());
        if (data == null) {
            return;
        }
        for (int c = 0; c < keys.size(); c++) {
            setTextKeepStyle(sheet, layout.firstDataRow(), c, "{{" + layout.tableKey() + "." + keys.get(c) + "}}");
        }
    }

    /** Removes the table rows below the first one, which the engine repeats when rendering. */
    private static void trimTableRows(Sheet sheet, int firstDataRow) {
        if (firstDataRow < 0) {
            return;
        }
        for (int r = sheet.getLastRowNum(); r > firstDataRow; r--) {
            Row row = sheet.getRow(r);
            if (row != null) {
                sheet.removeRow(row);
            }
        }
    }

    /** Reads the table's rows as maps by field name, skipping empty rows. */
    private static List<Map<String, Object>> extractRows(Sheet sheet, ExcelTemplateLayout layout) {
        List<String> keys = columnKeys(sheet, layout.columnHeaderRow());
        List<Map<String, Object>> rows = new ArrayList<>();
        for (int r = layout.firstDataRow(); r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            Map<String, Object> item = new LinkedHashMap<>();
            boolean empty = true;
            for (int c = 0; c < keys.size(); c++) {
                Cell cell = row.getCell(c);
                Object value = ExcelCellFormats.readTyped(cell);
                item.put(keys.get(c), value);
                if (value != null && !(value instanceof String text && text.isBlank())) {
                    empty = false;
                }
            }
            if (!empty) {
                rows.add(item);
            }
        }
        return rows;
    }

    /** Sets a cell's text, creating the cell if needed, and keeps its style. */
    private static void setTextKeepStyle(Sheet sheet, int rowIndex, int column, String text) {
        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            row = sheet.createRow(rowIndex);
        }
        Cell cell = row.getCell(column);
        if (cell == null) {
            cell = row.createCell(column);
        }
        CellStyle style = cell.getCellStyle();
        cell.setCellValue(text);
        cell.setCellStyle(style);
    }

    /** Returns a cell's value as text, or an empty string for a missing cell. */
    private static String cellText(Sheet sheet, int rowIndex, int column) {
        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            return "";
        }
        Cell cell = row.getCell(column);
        if (cell == null) {
            return "";
        }
        Object value = ExcelCellFormats.readTyped(cell);
        return value == null ? "" : String.valueOf(value);
    }
}
