package com.tx.template.excel;

import com.tx.template.excel.block.TemplateBlockExpander;
import com.tx.template.data.TemplateData;
import com.tx.template.exception.TemplateException;
import com.tx.template.exception.TemplateSyntaxException;
import com.tx.template.io.AtomicFiles;
import com.tx.template.excel.poi.PlaceholderRenderer;
import com.tx.template.excel.poi.TemplateProblems;
import lombok.extern.slf4j.Slf4j;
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
import java.util.List;

/**
 * Fills an .xlsx template with data from a map, a record or a JavaBean. Placeholders such as {@code {{key}}} are
 * replaced, {@code #each}, {@code #if} and {@code #unless} blocks repeat or hide rows, and a row that uses a list's
 * fields, such as {@code {{dwp.COMPANY_CD}}}, is repeated once per item. Print headers and footers are filled too.
 */
@Slf4j
public final class ExcelTemplateEngine {

    private ExcelTemplateEngine() {
    }

    /**
     * Renders a template file to an output file with the default settings.
     *
     * @param template the .xlsx template
     * @param output   file to write; it may be the template itself, and it changes only when rendering succeeds
     * @param data     the values for the template
     * @throws com.tx.template.exception.TemplateSyntaxException     if the template has mistakes
     * @throws com.tx.template.exception.MissingTemplateDataException in strict mode, if keys are missing
     * @throws TemplateException                                       if the template cannot be rendered
     */
    public static void render(Path template, Path output, Object data) {
        render(template, output, data, ExcelTemplateOptions.defaults());
    }

    /**
     * Renders a template file to an output file. The output's parent folders are created if needed.
     *
     * @param template the .xlsx template
     * @param output   file to write; it may be the template itself, and it changes only when rendering succeeds
     * @param data     the values for the template
     * @param options  strict mode, time zone and date formats; {@code null} for the defaults
     * @throws com.tx.template.exception.TemplateSyntaxException     if the template has mistakes
     * @throws com.tx.template.exception.MissingTemplateDataException in strict mode, if keys are missing
     * @throws TemplateException                                       if the template cannot be rendered
     */
    public static void render(Path template, Path output, Object data, ExcelTemplateOptions options) {
        if (template == null || output == null) {
            throw new TemplateException("Excel template and output paths are required");
        }
        long started = System.nanoTime();
        Summary[] summary = new Summary[1];
        try {
            AtomicFiles.write(output, out -> {
                try (InputStream in = Files.newInputStream(template)) {
                    summary[0] = fill(in, out, data, options);
                }
            });
        } catch (IOException exception) {
            throw new TemplateException("Failed to render Excel template: " + template, exception);
        }
        log.info("Excel template {} rendered to {}: {}", template.getFileName(), output.getFileName(),
                summary[0].describe(started));
    }

    /**
     * Renders a template into bytes with the default settings.
     *
     * @param template reads the .xlsx template
     * @param data     the values for the template
     * @return the rendered workbook's bytes
     * @throws com.tx.template.exception.TemplateSyntaxException     if the template has mistakes
     * @throws com.tx.template.exception.MissingTemplateDataException in strict mode, if keys are missing
     * @throws TemplateException                                       if the template cannot be rendered
     */
    public static byte[] render(InputStream template, Object data) {
        return render(template, data, ExcelTemplateOptions.defaults());
    }

    /**
     * Renders a template into bytes.
     *
     * @param template reads the .xlsx template
     * @param data     the values for the template
     * @param options  strict mode, time zone and date formats; {@code null} for the defaults
     * @return the rendered workbook's bytes
     * @throws com.tx.template.exception.TemplateSyntaxException     if the template has mistakes
     * @throws com.tx.template.exception.MissingTemplateDataException in strict mode, if keys are missing
     * @throws TemplateException                                       if the template cannot be rendered
     */
    public static byte[] render(InputStream template, Object data, ExcelTemplateOptions options) {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        render(template, out, data, options);
        return out.toByteArray();
    }

    /**
     * Renders a template into a stream with the default settings.
     *
     * @param template reads the .xlsx template
     * @param output   stream the workbook is written to
     * @param data     the values for the template
     * @throws com.tx.template.exception.TemplateSyntaxException     if the template has mistakes
     * @throws com.tx.template.exception.MissingTemplateDataException in strict mode, if keys are missing
     * @throws TemplateException                                       if the template cannot be rendered
     */
    public static void render(InputStream template, OutputStream output, Object data) {
        render(template, output, data, ExcelTemplateOptions.defaults());
    }

    /**
     * Renders a template into a stream. Nothing is written to the stream when rendering fails.
     *
     * @param template reads the .xlsx template
     * @param output   stream the workbook is written to
     * @param data     the values for the template
     * @param options  strict mode, time zone and date formats; {@code null} for the defaults
     * @throws com.tx.template.exception.TemplateSyntaxException     if the template has mistakes
     * @throws com.tx.template.exception.MissingTemplateDataException in strict mode, if keys are missing
     * @throws TemplateException                                       if the template cannot be rendered
     */
    public static void render(InputStream template, OutputStream output, Object data,
                              ExcelTemplateOptions options) {
        long started = System.nanoTime();
        Summary summary = fill(template, output, data, options);
        log.info("Excel template rendered: {}", summary.describe(started));
    }

    /** Fills every sheet and writes the workbook, and returns what was rendered for the log. */
    private static Summary fill(InputStream template, OutputStream output, Object data, ExcelTemplateOptions options) {
        if (template == null || output == null) {
            throw new TemplateException("Excel template and output streams are required");
        }
        boolean strict = options != null && options.strict();
        log.debug("Rendering an Excel template, strict {}", strict);
        TemplateData context = new TemplateData(data, strict,
                options == null ? ExcelTemplateOptions.defaults().dates() : options.dates());
        try (Workbook workbook = WorkbookFactory.create(template)) {
            List<String> problems = TemplateProblems.problems(workbook);
            if (!problems.isEmpty()) {
                throw new TemplateSyntaxException(problems);
            }
            context.dates().use1904(workbook instanceof Date1904Support dated && dated.isDate1904());
            int rows = 0;
            for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
                Sheet sheet = workbook.getSheetAt(i);
                fillSheet(sheet, context);
                rows += sheet.getLastRowNum() + 1;
            }
            context.checkNoneMissing();
            // Cached formula results still come from the template; make Excel recalculate on open.
            workbook.setForceFormulaRecalculation(true);
            workbook.write(output);
            return new Summary(workbook.getNumberOfSheets(), rows);
        } catch (IOException exception) {
            throw new TemplateException("Failed to render Excel template", exception);
        }
    }

    /**
     * Finds a template's misspelt names, block markers and formats without filling it. Rendering checks them too,
     * before anything is filled; this finds the mistakes before the data is read. Whether each {@code {{#each}}} has
     * its {@code {{/each}}} is only checked when rendering.
     *
     * @param template the template; read but not closed
     * @return each mistake with its place, such as {@code Data!B5: ...}; empty when there are none
     * @throws TemplateException if the template cannot be read
     */
    public static List<String> problems(InputStream template) {
        if (template == null) {
            throw new TemplateException("Excel template stream is required");
        }
        try (Workbook workbook = WorkbookFactory.create(template)) {
            return TemplateProblems.problems(workbook);
        } catch (IOException | RuntimeException unreadable) {
            throw new TemplateException("Failed to read Excel template: " + unreadable.getMessage(), unreadable);
        }
    }

    /**
     * Reads a cell's text for tests and diagnostics.
     *
     * @param cell the cell; may be {@code null}
     * @return text as is, a formula as its formula text, other values as Excel shows them, or {@code null} for a blank cell
     */
    public static String cellText(Cell cell) {
        String text = PlaceholderRenderer.cellText(cell);
        if (text != null || cell == null) {
            return text;
        }
        // A new formatter per call: DataFormatter is not thread-safe.
        String formatted = new DataFormatter().formatCellValue(cell);
        return formatted.isEmpty() ? null : formatted;
    }

    /** Fills a sheet's print header and footer, then lays out and fills its rows. */
    private static void fillSheet(Sheet sheet, TemplateData data) {
        data.onSheet(sheet.getSheetName());
        data.at(-1, -1);
        replaceHeaderFooter(sheet, data);
        TemplateBlockExpander.expand(sheet, data);
    }

    /**
     * Fills the placeholders in a sheet's print headers and footers. For .xlsx the raw text is used, because POI's
     * section accessors would mistake an escaped {@code &&R} in a value for the start of the right section.
     */
    private static void replaceHeaderFooter(Sheet sheet, TemplateData data) {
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
        // .xls: best effort through POI's left, center and right sections.
        replaceSections(sheet.getHeader(), data);
        replaceSections(sheet.getFooter(), data);
    }

    /** Fills the placeholders in the left, center and right sections of an .xls header or footer. */
    private static void replaceSections(HeaderFooter text, TemplateData data) {
        if (text == null) {
            return;
        }
        text.setLeft(PlaceholderRenderer.replaceInHeaderFooter(text.getLeft(), data));
        text.setCenter(PlaceholderRenderer.replaceInHeaderFooter(text.getCenter(), data));
        text.setRight(PlaceholderRenderer.replaceInHeaderFooter(text.getRight(), data));
    }

    /**
     * What a render produced, for its log line.
     *
     * @param sheets number of sheets
     * @param rows   number of rows on all sheets
     */
    private record Summary(int sheets, int rows) {

        /** Describes the render, with the time since it started. */
        String describe(long started) {
            return sheets + (sheets == 1 ? " sheet, " : " sheets, ") + rows + " rows in "
                    + (System.nanoTime() - started) / 1_000_000 + " ms";
        }
    }
}
