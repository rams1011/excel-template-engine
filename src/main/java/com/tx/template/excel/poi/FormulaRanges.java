package com.tx.template.excel.poi;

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
 * Rewrites the cell and range references in formulas after a sheet's rows have moved. Only .xlsx workbooks
 * are handled; a formula POI cannot parse is left as the template had it.
 */
public final class FormulaRanges {

    private FormulaRanges() {
    }

    /** Decides what a reference into the target sheet becomes. */
    @FunctionalInterface
    public interface Change {

        /**
         * Returns the new reference.
         *
         * @param reference a cell or range reference into the target sheet
         * @return the replacement, or {@code null} to keep the reference
         */
        Ptg apply(Ptg reference);
    }

    /**
     * Changes every reference into a sheet, in the formulas of all sheets and in named ranges. A named range is
     * left alone when the change would turn one of its references into a constant.
     *
     * @param sheet     the sheet whose references change
     * @param skipFirst first row of {@code sheet} whose formulas are skipped
     * @param skipLast  last row of {@code sheet} whose formulas are skipped
     * @param change    what each reference becomes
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
            // Named ranges always carry a sheet name, so only sheet-qualified references match.
            Ptg[] ptgs = parse(book, name.getRefersToFormula(), FormulaType.NAMEDRANGE, name.getSheetIndex(), -1);
            if (ptgs != null && apply(ptgs, false, target, change, false)) {
                name.setRefersToFormula(FormulaRenderer.toFormulaString(book, ptgs));
            }
        }
    }

    /**
     * A template cell's formula, parsed once and written to every row made from that cell.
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

        /**
         * Returns the formula text as written in the template.
         *
         * @return the formula text
         */
        public String formula() {
            return formula;
        }

        /**
         * Tells whether the formula has placeholders, which must be filled before it can be parsed.
         *
         * @return {@code true} when the formula contains a placeholder
         */
        public boolean hasPlaceholders() {
            return formula.contains("{{");
        }

        /**
         * Returns the same cell's formula with new text, such as the text with its placeholders filled.
         *
         * @param filled the new formula text
         * @return the parsed formula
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

        /**
         * Parses a cell's formula.
         *
         * @param cell a formula cell of the template
         * @return the parsed formula; one that cannot be parsed is written unchanged
         */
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

        /**
         * Writes the formula with its references into its own sheet changed.
         *
         * @param change what each reference becomes
         * @return the formula text
         */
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

    /** Parses formula text into tokens; returns {@code null} when it is empty or cannot be parsed. */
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
     * Changes the references in the tokens in place and tells whether the formula should be written back.
     * On {@code false} the tokens may still have changed, so the caller must discard them.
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

    /** Tells whether a token is a cell or range reference into the target sheet. */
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
