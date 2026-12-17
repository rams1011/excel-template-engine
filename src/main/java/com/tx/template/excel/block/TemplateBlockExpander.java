package com.tx.template.excel.block;

import com.tx.template.data.TemplateData;
import com.tx.template.exception.TemplateException;
import com.tx.template.exception.TemplateSyntaxException;
import com.tx.template.excel.poi.FormulaRanges;
import com.tx.template.excel.poi.PlaceholderRenderer;
import lombok.extern.slf4j.Slf4j;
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
import java.util.Locale;
import java.util.Map;
import java.util.TreeSet;
import java.util.stream.Collectors;

/**
 * Lays out a sheet's repeating rows: {@code #each}, {@code #if} and {@code #unless} blocks, and rows that use a
 * list's fields outside any block. Marker rows are removed.
 *
 * <p>The sheet is laid out in one pass without POI's {@code shiftRows}, which is slow on large sheets: a
 * {@link RowPlan} lists every output row, and each row is written once at its final place. Formulas, merged
 * cells, conditional formatting and comments are moved through the plan. Data validation, pictures, charts,
 * Excel tables and page breaks are not moved.</p>
 */
@Slf4j
public final class TemplateBlockExpander {

    /** Copies template rows to the scratch sheet without formulas and merges, which are placed separately. */
    private static final CellCopyPolicy ROW_COPY = new CellCopyPolicy.Builder()
            .cellFormula(false)
            .mergedRegions(false)
            .build();

    /** Copies styles and hyperlinks to output rows; values are written from the template text. */
    private static final CellCopyPolicy STYLE_COPY = new CellCopyPolicy.Builder()
            .cellValue(false)
            .cellFormula(false)
            .mergedRegions(false)
            .build();

    private TemplateBlockExpander() {
    }

    /**
     * Lays out a sheet's repeating rows and fills every placeholder in it.
     *
     * @param sheet the template sheet, changed in place
     * @param data  the values for the template
     * @throws TemplateSyntaxException if the blocks do not pair up, or an .xls sheet has repeating rows
     */
    public static void expand(Sheet sheet, TemplateData data) {
        List<TemplateBlock> blocks = TemplateBlockParser.parse(sheet);
        Map<Integer, String> tables = listTables(sheet, blocks, data);
        if (blocks.isEmpty() && tables.isEmpty()) {
            for (Row row : sheet) {
                PlaceholderRenderer.fillRow(row, data);
            }
            log.debug("Sheet {}: no repeating rows, {} rows filled", sheet.getSheetName(),
                    sheet.getPhysicalNumberOfRows());
            return;
        }
        if (!(sheet instanceof XSSFSheet xssf)) {
            throw new TemplateSyntaxException("Repeating rows (lists, #each, #if) need an .xlsx template: "
                    + sheet.getSheetName());
        }
        int templateRows = sheet.getLastRowNum() + 1;
        RowPlan plan = RowPlan.of(sheet.getLastRowNum(), blocks, tables, data);
        layOut(xssf, plan);
        if (log.isDebugEnabled()) {
            log.debug("Sheet {}: blocks [{}], list tables [{}]; {} template rows became {} rows", sheet.getSheetName(),
                    blocks.stream().map(block -> "#" + block.type().name().toLowerCase(Locale.ROOT) + " "
                            + block.path()).collect(Collectors.joining(", ")),
                    String.join(", ", new TreeSet<>(tables.values())), templateRows, plan.size());
        }
    }

    /** Finds the rows outside every block that use a list's fields, with the list's key by row. */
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

    /** Rewrites the sheet's rows as the plan lists them, then moves merges, formatting, comments and references. */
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

    /** Parses every formula of the template, by row and column. */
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

    /** Writes output row {@code k} from its template row, filling its placeholders and formulas. */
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
                // Write the value directly: copying the placeholder text first would add a shared string per row.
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

    /** Copies a row's cells as the policy says, plus the row's height, style and visibility. */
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

    /** Sets a cell's formula; a formula POI cannot write keeps the copied cached value. */
    private static void setFormula(Row row, int column, String formula) {
        Cell cell = row.getCell(column);
        if (cell == null) {
            cell = row.createCell(column);
        }
        try {
            cell.setCellFormula(formula);
        } catch (RuntimeException unparseable) {
            // The copied cached value stays in the cell.
        }
    }

    /**
     * Repeats each merged region for every copy of its rows. A merge that touches a marker row, or whose end
     * is ambiguous, is dropped.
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

    /** Moves conditional formatting ranges with their rows; a range over a repeated row covers every copy. */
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

    /**
     * A cell comment moved out of the way while the rows are rewritten.
     *
     * @param comment     the comment
     * @param templateRow its row in the template
     * @param column      its column
     */
    private record ParkedComment(XSSFComment comment, int templateRow, int column) {
    }

    /**
     * Moves every comment far below the template, so removing the template rows does not delete it.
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

    /** Puts each comment on the first row made from its template row, or removes it when there is none. */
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

    /** Returns a sheet name for the scratch sheet that the workbook does not use yet. */
    private static String scratchName(XSSFWorkbook workbook) {
        String name = "template-scratch";
        for (int i = 2; workbook.getSheet(name) != null; i++) {
            name = "template-scratch-" + i;
        }
        return name;
    }
}
