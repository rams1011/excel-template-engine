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
 * The QuickSolver All7 YTD report, the test data of every test: the report engine's demo template (a copy in
 * {@code src/test/resources/templates}) and its data elements.
 *
 * <p>The template's one sheet has six heading rows: the title, the report name, {@code Run Date: {{RUN_TIMESTAMP}}},
 * {@code YTD Through: {{YTD_THROUGH}}}, a blank row and the column headings. Rows 7 to 15 hold the lists:
 * {@code {{#each dwp}}} with company code, {@code DWP}, written premium and DIA rate; {@code {{#each surcharge}}} with
 * company code, {@code SURCHARGE}, amount and text; and {@code {{#unless surcharge}}} with a message. A test that
 * needs another layout changes cells of the copy ({@link #workbook(String...)}) or writes its own rows in place of
 * rows 7 to 15 ({@link #listRows(String[]...)}); the headings stay.
 */
public final class All7 {

    /** The time zone of every test: US Central (CST, CDT in summer). The build runs the tests in it too. */
    public static final ZoneId CST = ZoneId.of("America/Chicago");

    public static final String SHEET = "NewSolutionData";
    /** Rows 1 to 6 are headings; the first list row is row 7, index 6. */
    public static final int FIRST_LIST_ROW = 6;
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

    /** All the report's data: parameters, the {@code dwp} and {@code surcharge} lists and the {@code totals} row. */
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

    /** Written premium per company: 01 and 02. */
    public static List<Map<String, Object>> dwp() {
        return new ArrayList<>(List.of(dwp("01", "150000.50", "2.36"), dwp("02", "80000.00", "2.38")));
    }

    public static Map<String, Object> dwp(String company, String premium, String rate) {
        Map<String, Object> row = new LinkedHashMap<>();
        row.put("COMPANY_CD", company);
        row.put("WRITTEN_PREMIUM", premium == null ? null : new BigDecimal(premium));
        row.put("DIA_RATE", rate == null ? null : new BigDecimal(rate));
        return row;
    }

    /** Surcharges per company: 01 and 02. */
    public static List<Map<String, Object>> surcharges() {
        return new ArrayList<>(List.of(surcharge("01", "1011.00", "Late filing surcharge"),
                surcharge("02", "595.50", "Audit surcharge")));
    }

    public static Map<String, Object> surcharge(String company, String amount, String text) {
        Map<String, Object> row = new LinkedHashMap<>();
        row.put("CO_CODE", company);
        row.put("SURCHARGE_AMT", amount == null ? null : new BigDecimal(amount));
        row.put("SURCHARGE_TEXT", text);
        return row;
    }

    /** The one-row {@code totals} dataset of the CSV report. */
    public static Map<String, Object> totals() {
        Map<String, Object> row = new LinkedHashMap<>();
        row.put("COMPANIES", 2L);
        row.put("WRITTEN_PREMIUM", new BigDecimal("230000.50"));
        return row;
    }

    /** A map of the given names and values, in their order; values may be null. */
    public static Map<String, Object> row(Object... namesAndValues) {
        Map<String, Object> row = new LinkedHashMap<>();
        for (int i = 0; i < namesAndValues.length; i += 2) {
            row.put((String) namesAndValues[i], namesAndValues[i + 1]);
        }
        return row;
    }

    // ---- Excel ----

    public static Path templatePath() {
        try {
            return Path.of(resource("quicksolver-all7-ytd.xlsx").toURI());
        } catch (URISyntaxException e) {
            throw new IllegalStateException(e);
        }
    }

    /**
     * The template, with cells changed: pairs of an address such as {@code "A8"} and its new text. Empty text removes
     * the cell; text starting with {@code =} becomes a formula as Excel stores it, placeholders and all.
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
     * The template with its headings, and these rows in place of the list rows 7 to 15. Each row is the texts of
     * columns A, B, ...; text starting with {@code =} is a formula.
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

    public static byte[] bytes(Workbook workbook) {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        try (workbook) {
            workbook.write(out);
        } catch (java.io.IOException e) {
            throw new UncheckedIOException(e);
        }
        return out.toByteArray();
    }

    public static Workbook render(Workbook template, Object data) throws Exception {
        return render(template, data, ExcelTemplateOptions.defaults());
    }

    public static Workbook render(Workbook template, Object data, ExcelTemplateOptions options) throws Exception {
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(bytes(template)), data, options);
        return WorkbookFactory.create(new ByteArrayInputStream(rendered));
    }

    /** The cells of a row as Excel shows them, from column A to the given number of columns; "" for a blank cell. */
    public static List<String> shown(Sheet sheet, int rowIndex, int columns) {
        List<String> values = new ArrayList<>();
        Row row = sheet.getRow(rowIndex);
        for (int c = 0; c < columns; c++) {
            Cell cell = row == null ? null : row.getCell(c);
            values.add(cell == null ? "" : FORMATTER.formatCellValue(cell));
        }
        return values;
    }

    /** A column as Excel shows it (0 for A), from the first list row to the last row; "" for a blank cell. */
    public static List<String> listColumn(Sheet sheet, int column) {
        List<String> values = new ArrayList<>();
        for (int r = FIRST_LIST_ROW; r <= sheet.getLastRowNum(); r++) {
            values.add(shown(sheet, r, column + 1).get(column));
        }
        return values;
    }

    // ---- CSV ----

    /** The CSV template of the report: a heading line, a line per company and a trailer. */
    public static String csvTemplate() {
        try (InputStream in = resource("quicksolver-all7-ytd.csv.tmpl").openStream()) {
            return new String(in.readAllBytes(), StandardCharsets.UTF_8);
        } catch (java.io.IOException e) {
            throw new UncheckedIOException(e);
        }
    }

    public static Path csvTemplatePath() {
        try {
            return Path.of(resource("quicksolver-all7-ytd.csv.tmpl").toURI());
        } catch (URISyntaxException e) {
            throw new IllegalStateException(e);
        }
    }

    private static URL resource(String name) {
        URL url = All7.class.getResource("/templates/" + name);
        if (url == null) {
            throw new IllegalStateException(name + " must be in src/test/resources/templates");
        }
        return url;
    }
}
