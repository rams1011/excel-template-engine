package com.tx.excel.template.poi;

import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaRenderer;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.Area2DPtgBase;
import org.apache.poi.ss.formula.ptg.Area3DPxg;
import org.apache.poi.ss.formula.ptg.IntPtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.Ref3DPxg;
import org.apache.poi.ss.formula.ptg.RefPtgBase;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/**
 * Formula reference rewriting for the sheet layout. POI parses each formula into tokens; a {@link Change}
 * decides what each cell or range reference into one sheet becomes, and the formula is written back.
 * Only .xlsx workbooks are handled; a formula POI cannot parse is left exactly as the template had it.
 *
 * <p>{@link #rewriteReferences} sweeps every other formula in the workbook (and named ranges) once;
 * {@link Template} parses a template cell's formula once and renders it for every row generated from it.</p>
 */
public final class FormulaRanges {

    private FormulaRanges() {
    }

    /** Changes one reference that points into the target sheet: the replacement, or {@code null} for none. */
    @FunctionalInterface
    public interface Change {
        Ptg apply(Ptg reference);
    }

    /**
     * Applies {@code change} to every reference into {@code sheet}: in cell formulas on every sheet, except
     * those on rows {@code skipFirst..skipLast} of {@code sheet} itself, and in named ranges. A named range
     * is left alone when the change would turn one of its references into a constant.
     */
    public static void rewriteReferences(Sheet sheet, int skipFirst, int skipLast, Change change) {
        if (!(sheet.getWorkbook() instanceof XSSFWorkbook workbook)) {
            return;
        }
        XSSFEvaluationWorkbook book = XSSFEvaluationWorkbook.create(workbook);
        String target = sheet.getSheetName();
        for (int s = 0; s < workbook.getNumberOfSheets(); s++) {
            Sheet current = workbook.getSheetAt(s);
            boolean sameSheet = current == sheet;
            for (Row row : current) {
                if (sameSheet && row.getRowNum() >= skipFirst && row.getRowNum() <= skipLast) {
                    continue;
                }
                for (Cell cell : row) {
                    if (cell.getCellType() != CellType.FORMULA || cell.isPartOfArrayFormulaGroup()) {
                        continue;
                    }
                    Ptg[] ptgs = parse(book, cell.getCellFormula(), FormulaType.CELL, s, row.getRowNum());
                    if (ptgs != null && apply(ptgs, sameSheet, target, change, true)) {
                        cell.setCellFormula(FormulaRenderer.toFormulaString(book, ptgs));
                    }
                }
            }
        }
        for (Name name : workbook.getAllNames()) {
            if (name.isFunctionName()) {
                continue;
            }
            // Name ranges always carry a sheet name, so only sheet-qualified references are matched.
            Ptg[] ptgs = parse(book, name.getRefersToFormula(), FormulaType.NAMEDRANGE, name.getSheetIndex(), -1);
            if (ptgs != null && apply(ptgs, false, target, change, false)) {
                name.setRefersToFormula(FormulaRenderer.toFormulaString(book, ptgs));
            }
        }
    }

    /**
     * A cell formula parsed once and rendered many times with different reference changes: the block
     * expander writes one template formula into every row generated from it.
     */
    public static final class Template {

        private final String formula;
        private final Ptg[] ptgs;
        private final XSSFEvaluationWorkbook book;
        private final String sheetName;
        private final int sheetIndex;
        private final int rowIndex;

        private Template(String formula, Ptg[] ptgs, XSSFEvaluationWorkbook book, String sheetName,
                         int sheetIndex, int rowIndex) {
            this.formula = formula;
            this.ptgs = ptgs;
            this.book = book;
            this.sheetName = sheetName;
            this.sheetIndex = sheetIndex;
            this.rowIndex = rowIndex;
        }

        /** The template formula text, as written in the template. */
        public String formula() {
            return formula;
        }

        /** Whether the formula has {@code {{…}}} placeholders, which must be filled before it parses. */
        public boolean hasPlaceholders() {
            return formula.contains("{{");
        }

        /**
         * The same cell with its formula text replaced (its placeholders filled), parsed for rendering.
         *
         * @throws IllegalArgumentException if the new text is not a valid formula
         */
        public Template withFormula(String filled) {
            if (book == null) {
                return new Template(filled, null, null, sheetName, sheetIndex, rowIndex);
            }
            try {
                Ptg[] parsed = FormulaParser.parse(filled, book, FormulaType.CELL, sheetIndex, rowIndex);
                return new Template(filled, parsed, book, sheetName, sheetIndex, rowIndex);
            } catch (RuntimeException invalid) {
                throw new IllegalArgumentException(invalid.getMessage(), invalid);
            }
        }

        /** Parses the formula in {@code cell}; one that cannot be parsed renders unchanged. */
        public static Template of(Cell cell) {
            String formula = cell.getCellFormula();
            Sheet sheet = cell.getSheet();
            if (!(sheet.getWorkbook() instanceof XSSFWorkbook workbook) || cell.isPartOfArrayFormulaGroup()) {
                return new Template(formula, null, null, null, -1, cell.getRowIndex());
            }
            XSSFEvaluationWorkbook book = XSSFEvaluationWorkbook.create(workbook);
            Ptg[] ptgs = parse(book, formula, FormulaType.CELL, workbook.getSheetIndex(sheet), cell.getRowIndex());
            int index = workbook.getSheetIndex(sheet);
            return new Template(formula, ptgs, book, sheet.getSheetName(), index, cell.getRowIndex());
        }

        /** The formula with {@code change} applied to references into its own sheet. */
        public String render(Change change) {
            if (ptgs == null) {
                return formula;
            }
            Ptg[] copy = new Ptg[ptgs.length];
            for (int i = 0; i < ptgs.length; i++) {
                copy[i] = ptgs[i].copy();
            }
            return apply(copy, true, sheetName, change, true) ? FormulaRenderer.toFormulaString(book, copy) : formula;
        }
    }

    private static Ptg[] parse(XSSFEvaluationWorkbook book, String formula, FormulaType type, int sheetIndex,
                               int rowIndex) {
        if (formula == null || formula.isEmpty()) {
            return null;
        }
        try {
            return FormulaParser.parse(formula, book, type, sheetIndex, rowIndex);
        } catch (RuntimeException unparseable) {
            return null;
        }
    }

    /**
     * Applies {@code change} in place and returns whether the result should be written back. On
     * {@code false} the array may still have been modified, so callers must discard it.
     */
    private static boolean apply(Ptg[] ptgs, boolean sameSheet, String target, Change change, boolean allowConstants) {
        boolean any = false;
        for (int i = 0; i < ptgs.length; i++) {
            if (!pointsInto(ptgs[i], sameSheet, target)) {
                continue;
            }
            Ptg replacement = change.apply(ptgs[i]);
            if (replacement == null) {
                continue;
            }
            if (replacement instanceof IntPtg && !allowConstants) {
                return false;
            }
            ptgs[i] = replacement;
            any = true;
        }
        return any;
    }

    /** True for a cell or range reference into {@code target}: unqualified on that sheet, or qualified with its name. */
    private static boolean pointsInto(Ptg ptg, boolean sameSheet, String target) {
        if (ptg instanceof Area3DPxg area) {
            return area.getExternalWorkbookNumber() < 1 && area.getLastSheetName() == null
                    && target.equalsIgnoreCase(area.getSheetName());
        }
        if (ptg instanceof Ref3DPxg ref) {
            return ref.getExternalWorkbookNumber() < 1 && ref.getLastSheetName() == null
                    && target.equalsIgnoreCase(ref.getSheetName());
        }
        return sameSheet && (ptg instanceof Area2DPtgBase || ptg instanceof RefPtgBase);
    }
}
