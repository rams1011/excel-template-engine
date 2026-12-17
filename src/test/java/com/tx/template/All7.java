package com.tx.template;

import com.tx.template.excel.ExcelTemplateEngine;
import com.tx.template.excel.ExcelTemplateOptions;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.math.BigDecimal;
import java.net.URISyntaxException;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * Test data for every test: the QuickSolver All7 YTD template from the report engine's demo, and its data.
 * The template has six heading rows; rows 7 to 15 hold the {@code dwp} and {@code surcharge} lists.
 */
public final class All7 {

    /** The time zone of every test: US Central (CST, CDT in summer); the build runs the tests in it too. */
    public static final ZoneId CST = ZoneId.of("America/Chicago");

    /** The template's sheet. */
    public static final String SHEET = "NewSolutionData";
    /** Zero-based index of the first list row, row 7; rows 1 to 6 are headings. */
    public static final int FIRST_LIST_ROW = 6;
    /** The column headings of the template. */
    public static final String[] HEADINGS = {"Company Code", "Account Name", "Standard Premium", "Effective DIA Rate", "Surcharge"};

    public static final int REPORT_YEAR = 2026;
    public static final int REPORT_MONTH = 10;
    public static final LocalDate YTD_START = LocalDate.of(2026, 1, 1);
    public static final LocalDate YTD_END = LocalDate.of(2026, 10, 31);
    public static final String YTD_THROUGH = "10/2026";
    public static final LocalDateTime RUN_TIMESTAMP = LocalDateTime.of(2026, 11, 1, 2, 3, 4);

    private static final DataFormatter FORMATTER = new DataFormatter();

    private All7() {
    }

    /** Returns all the report's data: parameters, the {@code dwp} and {@code surcharge} lists and {@code totals}. */
    public static Map<String, Object> data() {
        Map<String, Object> data = new LinkedHashMap<>();
        data.put("REPORT_YEAR", REPORT_YEAR);
        data.put("REPORT_MONTH", REPORT_MONTH);
        data.put("YTD_START", YTD_START);
        data.put("YTD_END", YTD_END);
        data.put("YTD_THROUGH", YTD_THROUGH);
        data.put("RUN_TIMESTAMP", RUN_TIMESTAMP);
        data.put("dwp", dwp());
        data.put("surcharge", surcharges());
        data.put("totals", totals());
        return data;
    }

    /** Returns the written premium rows of companies 01 and 02. */
    public static List<Map<String, Object>> dwp() {
        return new ArrayList<>(List.of(dwp("01", "150000.50", "2.36"), dwp("02", "80000.00", "2.38")));
    }

    /** Returns one written premium row; a {@code null} premium or rate stays {@code null}. */
    public static Map<String, Object> dwp(String company, String premium, String rate) {
        Map<String, Object> row = new LinkedHashMap<>();
        row.put("COMPANY_CD", company);
        row.put("WRITTEN_PREMIUM", premium == null ? null : new BigDecimal(premium));
        row.put("DIA_RATE", rate == null ? null : new BigDecimal(rate));
        return row;
    }

    /** Returns the surcharge rows of companies 01 and 02. */
    public static List<Map<String, Object>> surcharges() {
        return new ArrayList<>(List.of(surcharge("01", "1011.00", "Late filing surcharge"),
                surcharge("02", "595.50", "Audit surcharge")));
    }

    /** Returns one surcharge row; a {@code null} amount stays {@code null}. */
    public static Map<String, Object> surcharge(String company, String amount, String text) {
        Map<String, Object> row = new LinkedHashMap<>();
        row.put("CO_CODE", company);
        row.put("SURCHARGE_AMT", amount == null ? null : new BigDecimal(amount));
        row.put("SURCHARGE_TEXT", text);
        return row;
    }

    /** Returns the one-row {@code totals} dataset of the CSV report. */
    public static Map<String, Object> totals() {
        Map<String, Object> row = new LinkedHashMap<>();
        row.put("COMPANIES", 2L);
        row.put("WRITTEN_PREMIUM", new BigDecimal("230000.50"));
        return row;
    }

    /** Returns a map of the given names and values, in their order; values may be {@code null}. */
    public static Map<String, Object> row(Object... namesAndValues) {
        Map<String, Object> row = new LinkedHashMap<>();
        for (int i = 0; i < namesAndValues.length; i += 2) {
            row.put((String) namesAndValues[i], namesAndValues[i + 1]);
        }
        return row;
    }

    // ---- Excel ----

    /** Returns the path of the Excel template. */
    public static Path templatePath() {
        try {
            return Path.of(resource("quicksolver-all7-ytd.xlsx").toURI());
        } catch (URISyntaxException e) {
            throw new IllegalStateException(e);
        }
    }

    /**
     * Returns the template with cells changed. Empty text removes a cell; text starting with {@code =} becomes a formula.
     *
     * @param addressesAndTexts pairs of a cell address, such as {@code "A8"}, and its new text
     * @return the changed template
     */
    public static XSSFWorkbook workbook(String... addressesAndTexts) {
        XSSFWorkbook workbook;
        try (InputStream in = resource("quicksolver-all7-ytd.xlsx").openStream()) {
            workbook = new XSSFWorkbook(in);
        } catch (java.io.IOException e) {
            throw new UncheckedIOException(e);
        }
        Sheet sheet = workbook.getSheetAt(0);
        for (int i = 0; i < addressesAndTexts.length; i += 2) {
            CellReference address = new CellReference(addressesAndTexts[i]);
            Row row = sheet.getRow(address.getRow()) == null ? sheet.createRow(address.getRow()) : sheet.getRow(address.getRow());
            set(row, address.getCol(), addressesAndTexts[i + 1]);
        }
        return workbook;
    }

    /**
     * Returns the template with its headings and the given rows in place of list rows 7 to 15.
     *
     * @param rows each row's texts for columns A, B and so on; text starting with {@code =} is a formula
     * @return the changed template
     */
    public static XSSFWorkbook listRows(String[]... rows) {
        XSSFWorkbook workbook = workbook();
        Sheet sheet = workbook.getSheetAt(0);
        for (int r = sheet.getLastRowNum(); r >= FIRST_LIST_ROW; r--) {
            if (sheet.getRow(r) != null) {
                sheet.removeRow(sheet.getRow(r));
            }
        }
        for (int r = 0; r < rows.length; r++) {
            Row row = sheet.createRow(FIRST_LIST_ROW + r);
            for (int c = 0; c < rows[r].length; c++) {
                set(row, c, rows[r][c]);
            }
        }
        return workbook;
    }

    /** Sets a cell's text; empty text removes the cell, and text starting with {@code =} becomes a formula. */
    private static void set(Row row, int column, String text) {
        if (text.isEmpty()) {
            if (row.getCell(column) != null) {
                row.removeCell(row.getCell(column));
            }
            return;
        }
        Cell cell = row.getCell(column) == null ? row.createCell(column) : row.getCell(column);
        if (text.startsWith("=")) {
            cell.setBlank();
            XSSFCell xssf = (XSSFCell) cell;
            if (xssf.getCTCell().isSetF()) {
                xssf.getCTCell().unsetF();
            }
            xssf.getCTCell().addNewF().setStringValue(text.substring(1));
        } else {
            cell.setCellValue(text);
        }
    }

    /** Writes a workbook to bytes and closes it. */
    public static byte[] bytes(Workbook workbook) {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        try (workbook) {
            workbook.write(out);
        } catch (java.io.IOException e) {
            throw new UncheckedIOException(e);
        }
        return out.toByteArray();
    }

    /** Renders a template workbook with the default settings and reads the result back. */
    public static Workbook render(Workbook template, Object data) throws Exception {
        return render(template, data, ExcelTemplateOptions.defaults());
    }

    /** Renders a template workbook and reads the result back. */
    public static Workbook render(Workbook template, Object data, ExcelTemplateOptions options) throws Exception {
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(bytes(template)), data, options);
        return WorkbookFactory.create(new ByteArrayInputStream(rendered));
    }

    /** Returns a row's cells as Excel shows them, from column A; "" for a blank cell. */
    public static List<String> shown(Sheet sheet, int rowIndex, int columns) {
        List<String> values = new ArrayList<>();
        Row row = sheet.getRow(rowIndex);
        for (int c = 0; c < columns; c++) {
            Cell cell = row == null ? null : row.getCell(c);
            values.add(cell == null ? "" : FORMATTER.formatCellValue(cell));
        }
        return values;
    }

    /** Returns a column as Excel shows it (0 for A), from the first list row down; "" for a blank cell. */
    public static List<String> listColumn(Sheet sheet, int column) {
        List<String> values = new ArrayList<>();
        for (int r = FIRST_LIST_ROW; r <= sheet.getLastRowNum(); r++) {
            values.add(shown(sheet, r, column + 1).get(column));
        }
        return values;
    }

    // ---- CSV ----

    /** Returns the CSV template's text: a heading line, a line per company and a trailer. */
    public static String csvTemplate() {
        try (InputStream in = resource("quicksolver-all7-ytd.csv.tmpl").openStream()) {
            return new String(in.readAllBytes(), StandardCharsets.UTF_8);
        } catch (java.io.IOException e) {
            throw new UncheckedIOException(e);
        }
    }

    /** Returns the path of the CSV template. */
    public static Path csvTemplatePath() {
        try {
            return Path.of(resource("quicksolver-all7-ytd.csv.tmpl").toURI());
        } catch (URISyntaxException e) {
            throw new IllegalStateException(e);
        }
    }

    /** Returns a template from {@code src/test/resources/templates}. */
    private static URL resource(String name) {
        URL url = All7.class.getResource("/templates/" + name);
        if (url == null) {
            throw new IllegalStateException(name + " must be in src/test/resources/templates");
        }
        return url;
    }
}
