package com.tx.excel.template;

import com.tx.excel.template.block.TemplateBlockExpander;
import com.tx.excel.template.data.ExcelTemplateData;
import com.tx.excel.template.exception.ExcelTemplateException;
import com.tx.excel.template.io.AtomicFiles;
import com.tx.excel.template.poi.PlaceholderRenderer;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Date1904Support;
import org.apache.poi.ss.usermodel.HeaderFooter;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTHeaderFooter;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTWorksheet;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;

/**
 * Fills an .xlsx template from data: a {@link Map}, a record or a JavaBean. Lists in it may be
 * collections, arrays, streams or JDBC {@link java.sql.ResultSet}s (see the README).
 *
 * <p>Scalar placeholders use {@code {{key}}} or {@code {{nested.key}}}. Visible block markers
 * {@code {{#each path}}} / {@code {{/each}}} and {@code {{#if path}}} / {@code {{/if}}} expand
 * or hide the rows between them (the area). A row that references a list key such as
 * {@code {{items.name}}} and is not inside {@code {{#each}}} is still treated as a single-row
 * table prototype. Excel print header and footer left/center/right are replaced the same way.</p>
 */
public final class ExcelTemplateEngine {

    private ExcelTemplateEngine() {
    }

    /**
     * Renders {@code template} to {@code output}, creating parent directories if needed. {@code output}
     * only changes once rendering succeeded, and it may be the template itself.
     */
    public static void render(Path template, Path output, Object data) {
        render(template, output, data, ExcelTemplateOptions.defaults());
    }

    /** As {@link #render(Path, Path, Map)}, with {@code options} (for example strict mode). */
    public static void render(Path template, Path output, Object data, ExcelTemplateOptions options) {
        if (template == null || output == null) {
            throw new ExcelTemplateException("Excel template and output paths are required");
        }
        try {
            AtomicFiles.write(output, out -> {
                try (InputStream in = Files.newInputStream(template)) {
                    render(in, out, data, options);
                }
            });
        } catch (IOException exception) {
            throw new ExcelTemplateException("Failed to render Excel template: " + template, exception);
        }
    }

    public static byte[] render(InputStream template, Object data) {
        return render(template, data, ExcelTemplateOptions.defaults());
    }

    public static byte[] render(InputStream template, Object data, ExcelTemplateOptions options) {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        render(template, out, data, options);
        return out.toByteArray();
    }

    public static void render(InputStream template, OutputStream output, Object data) {
        render(template, output, data, ExcelTemplateOptions.defaults());
    }

    /**
     * Renders {@code template} into {@code output}. In strict mode a
     * {@link com.tx.excel.template.exception.MissingTemplateDataException} is thrown before anything is
     * written to {@code output}.
     */
    public static void render(InputStream template, OutputStream output, Object data,
                              ExcelTemplateOptions options) {
        if (template == null || output == null) {
            throw new ExcelTemplateException("Excel template and output streams are required");
        }
        boolean strict = options != null && options.strict();
        ExcelTemplateData context = new ExcelTemplateData(data, strict,
                options == null ? ExcelTemplateOptions.defaults().dates() : options.dates());
        try (Workbook workbook = WorkbookFactory.create(template)) {
            context.dates().use1904(workbook instanceof Date1904Support dated && dated.isDate1904());
            for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
                fillSheet(workbook.getSheetAt(i), context);
            }
            context.checkNoneMissing();
            // Cached formula results still come from the template; make Excel recalculate on open.
            workbook.setForceFormulaRecalculation(true);
            workbook.write(output);
        } catch (IOException exception) {
            throw new ExcelTemplateException("Failed to render Excel template", exception);
        }
    }

    /**
     * Reads cell text for tests and diagnostics: text as is, formulas as the formula string, other values
     * as Excel displays them; {@code null} for a blank cell.
     */
    public static String cellText(Cell cell) {
        String text = PlaceholderRenderer.cellText(cell);
        if (text != null || cell == null) {
            return text;
        }
        // A new formatter per call: DataFormatter is not thread-safe, so it must not be shared.
        String formatted = new DataFormatter().formatCellValue(cell);
        return formatted.isEmpty() ? null : formatted;
    }

    /**
     * Per-sheet pipeline: print header and footer, then the rows. The block expander lays out lists,
     * {@code #each} and {@code #if} in one pass and fills every placeholder, each row exactly once with its
     * own data (so text inside data values is never treated as a placeholder).
     */
    private static void fillSheet(Sheet sheet, ExcelTemplateData data) {
        data.onSheet(sheet.getSheetName());
        data.at(-1, -1);
        replaceHeaderFooter(sheet, data);
        TemplateBlockExpander.expand(sheet, data);
    }

    /**
     * Print headers and footers. For .xlsx the placeholders are replaced in Excel's raw text, where the
     * {@code &L}/{@code &C}/{@code &R} section codes live: POI's left/center/right accessors split that text
     * naively and would mistake an escaped {@code &&R} in a value for the start of the right section.
     */
    private static void replaceHeaderFooter(Sheet sheet, ExcelTemplateData data) {
        if (sheet instanceof XSSFSheet xssf) {
            CTWorksheet worksheet = xssf.getCTWorksheet();
            if (!worksheet.isSetHeaderFooter()) {
                return;
            }
            CTHeaderFooter text = worksheet.getHeaderFooter();
            if (text.isSetOddHeader()) {
                text.setOddHeader(PlaceholderRenderer.replaceInHeaderFooter(text.getOddHeader(), data));
            }
            if (text.isSetOddFooter()) {
                text.setOddFooter(PlaceholderRenderer.replaceInHeaderFooter(text.getOddFooter(), data));
            }
            if (text.isSetEvenHeader()) {
                text.setEvenHeader(PlaceholderRenderer.replaceInHeaderFooter(text.getEvenHeader(), data));
            }
            if (text.isSetEvenFooter()) {
                text.setEvenFooter(PlaceholderRenderer.replaceInHeaderFooter(text.getEvenFooter(), data));
            }
            if (text.isSetFirstHeader()) {
                text.setFirstHeader(PlaceholderRenderer.replaceInHeaderFooter(text.getFirstHeader(), data));
            }
            if (text.isSetFirstFooter()) {
                text.setFirstFooter(PlaceholderRenderer.replaceInHeaderFooter(text.getFirstFooter(), data));
            }
            return;
        }
        // .xls: best effort through POI's sections.
        replaceSections(sheet.getHeader(), data);
        replaceSections(sheet.getFooter(), data);
    }

    private static void replaceSections(HeaderFooter text, ExcelTemplateData data) {
        if (text == null) {
            return;
        }
        text.setLeft(PlaceholderRenderer.replaceInHeaderFooter(text.getLeft(), data));
        text.setCenter(PlaceholderRenderer.replaceInHeaderFooter(text.getCenter(), data));
        text.setRight(PlaceholderRenderer.replaceInHeaderFooter(text.getRight(), data));
    }
}
