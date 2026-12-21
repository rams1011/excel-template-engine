package com.tx.template.excel.poi;

import com.tx.template.data.ValueFormats;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.HeaderFooter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTHeaderFooter;

import java.util.ArrayList;
import java.util.List;
import java.util.regex.Matcher;

/** Finds the mistakes in a workbook's placeholder formats, such as {@code {{DUE:dd/MM/yyy}}}, before anything is filled. */
public final class PlaceholderFormats {

    private PlaceholderFormats() {
    }

    /**
     * Checks the format of every placeholder in the cells, print headers and footers of a workbook.
     *
     * @param workbook the template
     * @return each mistake with its place, such as {@code Data!B5: ...}; empty when there are none
     */
    public static List<String> problems(Workbook workbook) {
        List<String> problems = new ArrayList<>();
        for (Sheet sheet : workbook) {
            for (String text : headersAndFooters(sheet)) {
                checkText(text, sheet.getSheetName() + " header/footer", problems);
            }
            for (Row row : sheet) {
                for (Cell cell : row) {
                    String where = sheet.getSheetName() + "!" + new CellReference(cell).formatAsString(false);
                    if (cell.getCellType() == CellType.FORMULA) {
                        checkFormula(cell.getCellFormula(), where, problems);
                    } else if (cell.getCellType() == CellType.STRING) {
                        checkText(cell.getStringCellValue(), where, problems);
                    }
                }
            }
        }
        return problems;
    }

    /** Checks the formats of the placeholders in text. */
    private static void checkText(String text, String where, List<String> problems) {
        if (text == null || !text.contains("{{")) {
            return;
        }
        Matcher placeholder = PlaceholderRenderer.placeholders(text);
        while (placeholder.find()) {
            check(placeholder.group(1), PlaceholderRenderer.format(placeholder), where, problems);
        }
    }

    /** Checks the formats of the placeholders in a formula, which must be inside quotes. */
    private static void checkFormula(String formula, String where, List<String> problems) {
        if (!formula.contains("{{")) {
            return;
        }
        for (FormulaPlaceholders.Found placeholder : FormulaPlaceholders.find(formula)) {
            if (check(placeholder.path(), placeholder.format(), where, problems) && placeholder.quote() == 0) {
                problems.add(where + ": " + FormulaPlaceholders.formatOutsideQuotes(placeholder));
            }
        }
    }

    /** Checks one placeholder's format; returns {@code true} if it has a format that is valid. */
    private static boolean check(String path, String format, String where, List<String> problems) {
        if (format == null) {
            return false;
        }
        if (format.isEmpty()) {
            problems.add(where + ": {{" + path + ":}} has no format after the colon; write {{" + path + "}} or {{"
                    + path + ":format}}");
            return false;
        }
        if (!ValueFormats.isFormat(format)) {
            problems.add(where + ": {{" + path + ":" + format + "}}: " + ValueFormats.notAFormat(format));
            return false;
        }
        return true;
    }

    /** Returns the text of a sheet's print headers and footers: raw for .xlsx, by section for .xls. */
    private static List<String> headersAndFooters(Sheet sheet) {
        List<String> texts = new ArrayList<>();
        if (sheet instanceof XSSFSheet xssf) {
            if (xssf.getCTWorksheet().isSetHeaderFooter()) {
                CTHeaderFooter text = xssf.getCTWorksheet().getHeaderFooter();
                texts.add(text.getOddHeader());
                texts.add(text.getOddFooter());
                texts.add(text.getEvenHeader());
                texts.add(text.getEvenFooter());
                texts.add(text.getFirstHeader());
                texts.add(text.getFirstFooter());
            }
            return texts;
        }
        for (HeaderFooter text : List.of(sheet.getHeader(), sheet.getFooter())) {
            texts.add(text.getLeft());
            texts.add(text.getCenter());
            texts.add(text.getRight());
        }
        return texts;
    }
}
