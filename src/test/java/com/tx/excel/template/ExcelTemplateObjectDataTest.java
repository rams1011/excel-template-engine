package com.tx.excel.template;

import com.tx.excel.template.exception.ExcelTemplateException;
import com.tx.excel.template.exception.MissingTemplateDataException;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.math.BigDecimal;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.Optional;
import java.util.stream.Stream;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Records, JavaBeans, ResultSets and streams as template data. */
class ExcelTemplateObjectDataTest {

    record Customer(String name, Address address) {
    }

    record Address(String city) {
    }

    record Invoice(String number, Customer customer, List<Line> lines, Optional<String> note) {
    }

    /** A JavaBean with getters, a boolean {@code is} getter and a public field. */
    public static final class Line {
        public String unit = "pcs";
        private final String sku;
        private final int qty;

        Line(String sku, int qty) {
            this.sku = sku;
            this.qty = qty;
        }

        public String getSku() {
            return sku;
        }

        public int getQty() {
            return qty;
        }

        public boolean isBulk() {
            return qty >= 10;
        }
    }

    @Test
    void recordRootWithNestedRecordsBeansAndOptional() throws Exception {
        Invoice invoice = new Invoice("INV-7", new Customer("Acme", new Address("Pune")),
                List.of(new Line("A1", 2), new Line("B2", 12)), Optional.of("Thanks"));
        try (Workbook out = render(template(
                new String[] {"{{number}}", "{{customer.name}}", "{{Customer.Address.City}}", "{{note}}"},
                new String[] {"{{lines.sku}}", "{{lines.qty}}", "{{lines.bulk}}", "{{lines.unit}}"},
                new String[] {"end"}), invoice)) {
            Sheet sheet = out.getSheetAt(0);
            assertEquals(List.of("INV-7", "Acme", "Pune", "Thanks"), texts(sheet.getRow(0), 4));
            assertEquals("A1", sheet.getRow(1).getCell(0).getStringCellValue());
            assertEquals(2.0, sheet.getRow(1).getCell(1).getNumericCellValue());
            assertEquals(false, sheet.getRow(1).getCell(2).getBooleanCellValue());
            assertEquals("pcs", sheet.getRow(1).getCell(3).getStringCellValue());
            assertEquals(true, sheet.getRow(2).getCell(2).getBooleanCellValue());
            assertEquals("end", sheet.getRow(3).getCell(0).getStringCellValue());
        }
    }

    @Test
    void resultSetRowsFillATableByColumnLabel() throws Exception {
        try (Connection db = DriverManager.getConnection("jdbc:h2:mem:report;DB_CLOSE_DELAY=-1");
             Statement sql = db.createStatement()) {
            sql.execute("CREATE TABLE orders(id BIGINT, customer VARCHAR(40), amount DECIMAL(12,2), placed DATE, "
                    + "notes CLOB, photo BLOB)");
            sql.execute("INSERT INTO orders VALUES (1, 'Acme', 1250.50, DATE '2026-03-01', 'Rush', X'01'), "
                    + "(2, 'Bolt', NULL, NULL, NULL, NULL)");
            try (ResultSet rows = sql.executeQuery(
                    "SELECT id, customer AS client, amount, placed, notes, photo FROM orders ORDER BY id")) {
                try (Workbook out = render(template(
                        new String[] {"{{#if orders}}"},
                        new String[] {"Orders"},
                        new String[] {"{{/if}}"},
                        new String[] {"{{orders.id}}", "{{orders.CLIENT}}", "{{orders.amount}}", "{{orders.notes}}",
                                "{{orders.photo}}"}),
                        Map.of("orders", rows), ExcelTemplateOptions.defaults().strict(true))) {
                    Sheet sheet = out.getSheetAt(0);
                    assertEquals("Orders", sheet.getRow(0).getCell(0).getStringCellValue());
                    Row first = sheet.getRow(1);
                    assertEquals(1.0, first.getCell(0).getNumericCellValue());
                    assertEquals("Acme", first.getCell(1).getStringCellValue());
                    assertEquals(1250.5, first.getCell(2).getNumericCellValue());
                    assertEquals("Rush", first.getCell(3).getStringCellValue());
                    assertEquals(CellType.BLANK, first.getCell(4).getCellType());
                    Row second = sheet.getRow(2);
                    assertEquals("Bolt", second.getCell(1).getStringCellValue());
                    assertEquals(CellType.BLANK, second.getCell(2).getCellType());
                }
            }
        }
    }

    @Test
    void strictModeReportsAColumnTheQueryDidNotSelect() throws Exception {
        try (Connection db = DriverManager.getConnection("jdbc:h2:mem:strict");
             Statement sql = db.createStatement()) {
            ResultSet rows = sql.executeQuery("SELECT 'a' AS name");
            MissingTemplateDataException error = assertThrows(MissingTemplateDataException.class, () -> render(
                    template(new String[] {"{{rows.name}}", "{{rows.price}}"}),
                    Map.of("rows", rows), ExcelTemplateOptions.defaults().strict(true)));
            assertEquals(Map.of("rows.price", "S!B1"), error.missing());
        }
    }

    @Test
    void oneShotStreamIsReadOnceAndUsedEverywhere() throws Exception {
        Stream<Map<String, Object>> items = Stream.of(Map.of("name", "a"), Map.of("name", "b"));
        try (Workbook out = render(template(
                new String[] {"{{#if items}}"},
                new String[] {"Items"},
                new String[] {"{{/if}}"},
                new String[] {"{{#each items}}"},
                new String[] {"{{name}}"},
                new String[] {"{{/each}}"},
                new String[] {"{{#each counts}}"},
                new String[] {"{{counts}}"},
                new String[] {"{{/each}}"}), Map.of("items", items, "counts", new int[] {7, 8}))) {
            Sheet sheet = out.getSheetAt(0);
            List<Object> column = new ArrayList<>();
            for (Row row : sheet) {
                column.add(row.getCell(0).getCellType() == CellType.NUMERIC
                        ? row.getCell(0).getNumericCellValue() : row.getCell(0).getStringCellValue());
            }
            assertEquals(List.of("Items", "a", "b", 7.0, 8.0), column);
        }
    }

    @Test
    void rootThatIsNotAnObjectWithFieldsIsRejected() {
        ExcelTemplateException error = assertThrows(ExcelTemplateException.class,
                () -> render(template(new String[] {"{{x}}"}), "just text"));
        assertTrue(error.getMessage().contains("java.lang.String"), error.getMessage());
    }

    public static final class Broken {
        public String getValue() {
            throw new IllegalStateException("lazy load failed");
        }
    }

    @Test
    void failingGetterNamesThePropertyAndCause() {
        ExcelTemplateException error = assertThrows(ExcelTemplateException.class,
                () -> render(template(new String[] {"{{value}}"}), new Broken()));
        assertTrue(error.getMessage().contains("Value") && error.getMessage().contains("lazy load failed"),
                error.getMessage());
    }

    @Test
    void bigDecimalFromAPojoKeepsItsValue() throws Exception {
        record Total(BigDecimal amount) {
        }
        try (Workbook out = render(template(new String[] {"{{amount}}"}), new Total(new BigDecimal("19.99")))) {
            assertEquals(19.99, out.getSheetAt(0).getRow(0).getCell(0).getNumericCellValue());
        }
    }

    private static List<String> texts(Row row, int cells) {
        List<String> values = new ArrayList<>();
        for (int c = 0; c < cells; c++) {
            values.add(row.getCell(c).getStringCellValue());
        }
        return values;
    }

    private static XSSFWorkbook template(String[]... rows) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("S");
        for (int r = 0; r < rows.length; r++) {
            Row row = sheet.createRow(r);
            for (int c = 0; c < rows[r].length; c++) {
                row.createCell(c).setCellValue(rows[r][c]);
            }
        }
        return workbook;
    }

    private static Workbook render(XSSFWorkbook template, Object data) throws Exception {
        return render(template, data, ExcelTemplateOptions.defaults());
    }

    private static Workbook render(XSSFWorkbook template, Object data, ExcelTemplateOptions options) throws Exception {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        template.write(bytes);
        byte[] rendered = ExcelTemplateEngine.render(new ByteArrayInputStream(bytes.toByteArray()), data, options);
        return WorkbookFactory.create(new ByteArrayInputStream(rendered));
    }
}
