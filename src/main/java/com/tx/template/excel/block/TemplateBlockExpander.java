package com.tx.template.excel.block;

import com.tx.template.data.TemplateData;
import com.tx.template.exception.TemplateException;
import com.tx.template.exception.TemplateSyntaxException;
import com.tx.template.excel.poi.FormulaRanges;
import com.tx.template.excel.poi.PlaceholderRenderer;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellCopyPolicy;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.ConditionalFormatting;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.SheetConditionalFormatting;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFComment;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTRow;

import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * Lays out a sheet's repeating rows: {@code #each} and {@code #if} blocks, and one-row list tables
 * ({@code {{dwp.COMPANY_CD}}} outside any block). Marker rows are removed.
 *
 * <p>The whole sheet is laid out in one pass, without POI's {@code shiftRows}: in POI 5.2 every
 * {@code shiftRows} call costs time quadratic in the sheet's row count, which made nested blocks and big
 * lists slow. Instead a {@link RowPlan} lists every output row first, the template rows are copied to a
 * scratch sheet, and each output row is written once at its final place. What {@code shiftRows} would
 * have moved is mapped through the plan instead: formulas on every sheet and in named ranges, merged
 * cells, conditional formatting ranges and cell comments.</p>
 *
 * <p>Not moved (as before): data validation ranges, pictures and charts, Excel tables, page breaks.</p>
 */
public final class TemplateBlockExpander {

    /** Formulas are rendered through the plan and merges are placed separately. */
    private static final CellCopyPolicy ROW_COPY = new CellCopyPolicy.Builder()
            .cellFormula(false)
            .mergedRegions(false)
            .build();

    /** For output rows: styles and hyperlinks only; values are written from the template text. */
    private static final CellCopyPolicy STYLE_COPY = new CellCopyPolicy.Builder()
            .cellValue(false)
            .cellFormula(false)
            .mergedRegions(false)
            .build();

    private TemplateBlockExpander() {
    }

    /** Lays out {@code sheet} and fills every placeholder in it. */
    public static void expand(Sheet sheet, TemplateData data) {
        List<TemplateBlock> blocks = TemplateBlockParser.parse(sheet);
        Map<Integer, String> tables = listTables(sheet, blocks, data);
        if (blocks.isEmpty() && tables.isEmpty()) {
            for (Row row : sheet) {
                PlaceholderRenderer.fillRow(row, data);
            }
            return;
        }
        if (!(sheet instanceof XSSFSheet xssf)) {
            throw new TemplateSyntaxException("Repeating rows (lists, #each, #if) need an .xlsx template: "
                    + sheet.getSheetName());
        }
        layOut(xssf, RowPlan.of(sheet.getLastRowNum(), blocks, tables, data));
    }

    /** Rows outside every block whose first list placeholder makes them a one-row table, by list key. */
    private static Map<Integer, String> listTables(Sheet sheet, List<TemplateBlock> blocks, TemplateData data) {
        Map<Integer, String> tables = new HashMap<>();
        int block = 0;
        for (Row row : sheet) {
            int r = row.getRowNum();
            while (block < blocks.size() && blocks.get(block).closeRow() < r) {
                block++;
            }
            if (block < blocks.size() && blocks.get(block).openRow() <= r) {
                continue;
            }
            String key = PlaceholderRenderer.listKey(row, data);
            if (key != null) {
                tables.put(r, key);
            }
        }
        return tables;
    }

    private static void layOut(XSSFSheet sheet, RowPlan plan) {
        XSSFWorkbook workbook = sheet.getWorkbook();
        int lastRow = sheet.getLastRowNum();
        // Read everything positional before the rows go away.
        Map<Integer, Map<Integer, FormulaRanges.Template>> formulas = templateFormulas(sheet);
        List<CellRangeAddress> merges = sheet.getMergedRegions();
        List<ParkedComment> comments = parkComments(sheet, lastRow);

        XSSFSheet scratch = workbook.createSheet(scratchName(workbook));
        try {
            for (Row row : sheet) {
                XSSFRow copy = scratch.createRow(row.getRowNum());
                copyRow((XSSFRow) row, copy, ROW_COPY);
            }
            List<Integer> allMerges = new ArrayList<>();
            for (int i = 0; i < sheet.getNumMergedRegions(); i++) {
                allMerges.add(i);
            }
            sheet.removeMergedRegions(allMerges);
            List<Row> templateRows = new ArrayList<>();
            sheet.forEach(templateRows::add);
            // Top first: POI finds a row's place by counting the rows above it.
            for (Row row : templateRows) {
                sheet.removeRow(row);
            }

            // Bottom first, for the same reason: each new row then has no rows above it yet.
            for (int k = plan.size() - 1; k >= 0; k--) {
                writeRow(sheet, scratch, plan, k, formulas);
            }
        } finally {
            workbook.removeSheetAt(workbook.getSheetIndex(scratch));
        }
        placeMerges(sheet, plan, merges);
        mapConditionalFormatting(sheet, plan);
        placeComments(sheet, plan, comments);
        // This sheet's own formulas were rendered row by row; now everything that points at it.
        FormulaRanges.rewriteReferences(sheet, 0, Integer.MAX_VALUE, reference -> plan.map(reference, List.of()));
    }

    private static Map<Integer, Map<Integer, FormulaRanges.Template>> templateFormulas(Sheet sheet) {
        Map<Integer, Map<Integer, FormulaRanges.Template>> formulas = new HashMap<>();
        for (Row row : sheet) {
            for (Cell cell : row) {
                if (cell.getCellType() == CellType.FORMULA) {
                    formulas.computeIfAbsent(row.getRowNum(), key -> new HashMap<>())
                            .put(cell.getColumnIndex(), FormulaRanges.Template.of(cell));
                }
            }
        }
        return formulas;
    }

    private static void writeRow(XSSFSheet sheet, XSSFSheet scratch, RowPlan plan, int k,
                                 Map<Integer, Map<Integer, FormulaRanges.Template>> formulas) {
        RowPlan.OutputRow output = plan.row(k);
        XSSFRow source = scratch.getRow(output.templateRow());
        if (source == null) {
            return;
        }
        XSSFRow dest = sheet.createRow(k);
        copyRow(source, dest, STYLE_COPY);
        for (Cell from : source) {
            Cell to = dest.getCell(from.getColumnIndex());
            if (to == null) {
                to = dest.createCell(from.getColumnIndex());
                to.setCellStyle(from.getCellStyle());
            }
            switch (from.getCellType()) {
                // Placeholder text goes straight to its value: writing the "{{...}}" first would cost a
                // shared-string entry per row, the slowest part of copying.
                case STRING -> {
                    String text = from.getStringCellValue();
                    if (text.contains("{{")) {
                        output.data().at(output.templateRow(), from.getColumnIndex());
                        PlaceholderRenderer.fillText(to, text, output.data());
                    } else {
                        to.setCellValue(from.getRichStringCellValue());
                    }
                }
                case NUMERIC -> to.setCellValue(from.getNumericCellValue());
                case BOOLEAN -> to.setCellValue(from.getBooleanCellValue());
                case ERROR -> to.setCellErrorValue(from.getErrorCellValue());
                default -> {
                    // Blank keeps just the style; formulas are written below.
                }
            }
        }
        Map<Integer, FormulaRanges.Template> rowFormulas = formulas.get(output.templateRow());
        if (rowFormulas != null) {
            rowFormulas.forEach((column, template) -> {
                FormulaRanges.Template filled = template;
                if (template.hasPlaceholders()) {
                    output.data().at(output.templateRow(), column);
                    try {
                        filled = template.withFormula(PlaceholderRenderer.fillFormula(template.formula(), output.data()));
                    } catch (IllegalArgumentException invalid) {
                        throw PlaceholderRenderer.invalidFormula(sheet.getSheetName(), output.templateRow(), column,
                                template.formula(), invalid);
                    }
                }
                setFormula(dest, column, filled.render(reference -> plan.map(reference, output.path())));
            });
        }
    }

    /** Cells as {@code policy} says, plus the row's own height, style, and visibility. */
    private static void copyRow(XSSFRow source, XSSFRow dest, CellCopyPolicy policy) {
        dest.copyRowFrom(source, policy);
        CTRow from = source.getCTRow();
        CTRow to = dest.getCTRow();
        if (from.isSetS()) {
            to.setS(from.getS());
        }
        if (from.isSetCustomFormat()) {
            to.setCustomFormat(from.getCustomFormat());
        }
        if (from.isSetHt()) {
            to.setHt(from.getHt());
        }
        if (from.isSetCustomHeight()) {
            to.setCustomHeight(from.getCustomHeight());
        }
        if (from.isSetHidden()) {
            to.setHidden(from.getHidden());
        }
        if (from.isSetOutlineLevel()) {
            to.setOutlineLevel(from.getOutlineLevel());
        }
        if (from.isSetCollapsed()) {
            to.setCollapsed(from.getCollapsed());
        }
        if (from.isSetThickTop()) {
            to.setThickTop(from.getThickTop());
        }
        if (from.isSetThickBot()) {
            to.setThickBot(from.getThickBot());
        }
    }

    private static void setFormula(Row row, int column, String formula) {
        Cell cell = row.getCell(column);
        if (cell == null) {
            cell = row.createCell(column);
        }
        try {
            cell.setCellFormula(formula);
        } catch (RuntimeException unparseable) {
            // POI cannot write this formula back; the copied cached value stays in the cell.
        }
    }

    /**
     * Repeats each merged region for every iteration: a merge from template row {@code a} to {@code b} is
     * placed from each output of {@code a} to the output of {@code b} in the same iteration. Merges that
     * touch marker rows, or whose end is ambiguous, are dropped.
     */
    private static void placeMerges(Sheet sheet, RowPlan plan, List<CellRangeAddress> merges) {
        for (CellRangeAddress region : merges) {
            for (int k : plan.outputsOf(region.getFirstRow())) {
                int end = k;
                if (region.getLastRow() != region.getFirstRow()) {
                    int[] range = plan.range(region.getLastRow(), plan.row(k).path());
                    if (range == null || range[0] != range[1] || range[0] < k) {
                        continue;
                    }
                    end = range[0];
                }
                // Copies of non-overlapping template merges cannot overlap each other.
                sheet.addMergedRegionUnsafe(new CellRangeAddress(k, end, region.getFirstColumn(), region.getLastColumn()));
            }
        }
    }

    /** Conditional formatting ranges follow their rows; a range over a repeated row covers every copy. */
    private static void mapConditionalFormatting(Sheet sheet, RowPlan plan) {
        SheetConditionalFormatting formatting = sheet.getSheetConditionalFormatting();
        for (int i = formatting.getNumConditionalFormattings() - 1; i >= 0; i--) {
            ConditionalFormatting rule = formatting.getConditionalFormattingAt(i);
            List<CellRangeAddress> mapped = new ArrayList<>();
            for (CellRangeAddress range : rule.getFormattingRanges()) {
                int[] rows = plan.mapRows(range.getFirstRow(), range.getLastRow());
                if (rows != null) {
                    mapped.add(new CellRangeAddress(rows[0], rows[1], range.getFirstColumn(), range.getLastColumn()));
                }
            }
            if (mapped.isEmpty()) {
                formatting.removeConditionalFormatting(i);
            } else {
                rule.setFormattingRanges(mapped.toArray(new CellRangeAddress[0]));
            }
        }
    }

    private record ParkedComment(XSSFComment comment, int templateRow, int column) {
    }

    /**
     * Moves every comment far below the template, where neither removing the template rows (which
     * deletes a row's comments) nor placing comments at their final rows can collide with it.
     */
    private static List<ParkedComment> parkComments(XSSFSheet sheet, int lastRow) {
        int park = SpreadsheetVersion.EXCEL2007.getLastRowIndex() - lastRow;
        List<ParkedComment> parked = new ArrayList<>();
        for (Map.Entry<CellAddress, XSSFComment> entry : new ArrayList<>(sheet.getCellComments().entrySet())) {
            CellAddress address = entry.getKey();
            parked.add(new ParkedComment(entry.getValue(), address.getRow(), address.getColumn()));
            entry.getValue().setAddress(park + address.getRow(), address.getColumn());
        }
        return parked;
    }

    /** A comment lands on the first row generated from its template row, or is removed with it. */
    private static void placeComments(XSSFSheet sheet, RowPlan plan, List<ParkedComment> comments) {
        for (ParkedComment parked : comments) {
            int[] range = plan.range(parked.templateRow(), List.of());
            if (range == null) {
                // Removing through a cell also removes the comment's drawing shape.
                CellAddress address = parked.comment().getAddress();
                XSSFRow holder = sheet.getRow(address.getRow());
                boolean temporary = holder == null;
                if (temporary) {
                    holder = sheet.createRow(address.getRow());
                }
                Cell cell = holder.getCell(address.getColumn());
                (cell == null ? holder.createCell(address.getColumn()) : cell).removeCellComment();
                if (temporary) {
                    sheet.removeRow(holder);
                }
            } else {
                parked.comment().setAddress(range[0], parked.column());
            }
        }
    }

    private static String scratchName(XSSFWorkbook workbook) {
        String name = "template-scratch";
        for (int i = 2; workbook.getSheet(name) != null; i++) {
            name = "template-scratch-" + i;
        }
        return name;
    }
}
