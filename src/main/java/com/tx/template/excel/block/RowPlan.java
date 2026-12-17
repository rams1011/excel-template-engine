package com.tx.template.excel.block;

import com.tx.template.data.TemplateData;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.ptg.AreaPtg;
import org.apache.poi.ss.formula.ptg.AreaPtgBase;
import org.apache.poi.ss.formula.ptg.IntPtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.RefPtgBase;

import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * The output rows of one sheet, planned before the sheet changes, and the mapping from template rows to output
 * rows that formulas, merged cells, conditional formatting and comments use.
 *
 * <p>Ordinary rows appear once, {@code #each} bodies and list rows once per item, shown {@code #if} bodies once,
 * and marker rows not at all. Each output row keeps its template row and its iteration path. Rows are planned
 * depth-first, so the rows of one template row in one iteration are next to each other, which lets
 * {@link #range} use a binary search.</p>
 */
final class RowPlan {

    private static final int MAX_ROW = SpreadsheetVersion.EXCEL2007.getLastRowIndex();

    /**
     * One level of iteration.
     *
     * @param block the enclosing block
     * @param index the item of the block; {@code 0} for a shown {@code #if}
     */
    record Frame(TemplateBlock block, int index) {
    }

    /**
     * A planned output row.
     *
     * @param templateRow the template row it copies
     * @param data        the values it is filled with
     * @param path        its iteration path, outermost block first
     */
    record OutputRow(int templateRow, TemplateData data, List<Frame> path) {
    }

    private final int lastTemplateRow;
    private final List<OutputRow> rows = new ArrayList<>();
    private final Map<Integer, List<Integer>> byTemplateRow = new HashMap<>();

    private RowPlan(int lastTemplateRow) {
        this.lastTemplateRow = lastTemplateRow;
    }

    /**
     * Plans the output rows of a whole sheet.
     *
     * @param lastRow last zero-based row of the template
     * @param blocks  the sheet's top-level blocks
     * @param tables  the list key of each row outside blocks that uses a list's fields
     * @param data    the values for the template
     * @return the plan
     * @throws IllegalStateException if the sheet would need more rows than Excel allows
     */
    static RowPlan of(int lastRow, List<TemplateBlock> blocks, Map<Integer, String> tables, TemplateData data) {
        RowPlan plan = new RowPlan(lastRow);
        int block = 0;
        int row = 0;
        while (row <= lastRow) {
            if (block < blocks.size() && blocks.get(block).openRow() == row) {
                TemplateBlock top = blocks.get(block++);
                plan.block(top, data, List.of());
                row = top.closeRow() + 1;
            } else if (tables.containsKey(row)) {
                plan.table(row, tables.get(row), data);
                row++;
            } else {
                plan.emit(row++, data, List.of());
            }
        }
        if (plan.size() > MAX_ROW + 1) {
            throw new IllegalStateException("Rendered sheet needs " + plan.size() + " rows; Excel allows " + (MAX_ROW + 1));
        }
        return plan;
    }

    /** Plans a block: each item of an {@code #each}, or the body of a shown {@code #if} or {@code #unless}. */
    private void block(TemplateBlock block, TemplateData data, List<Frame> path) {
        data.at(block.openRow(), block.openColumn());
        if (block.type() == TemplateBlock.Type.EACH) {
            List<?> items = data.listAt(block.path());
            for (int i = 0; i < items.size(); i++) {
                body(block, data.forTableRow(block.path(), items.get(i)), append(path, new Frame(block, i)));
            }
        } else if (data.isTruthy(block.path()) == (block.type() == TemplateBlock.Type.IF)) {
            // #if shows its rows for a true value, #unless for a false, empty or missing one.
            body(block, data, append(path, new Frame(block, 0)));
        }
    }

    /** Plans a block body's rows in order, planning nested blocks where they start. */
    private void body(TemplateBlock block, TemplateData data, List<Frame> path) {
        List<TemplateBlock> children = block.children();
        int child = 0;
        int row = block.bodyStart();
        while (row <= block.bodyEnd()) {
            if (child < children.size() && children.get(child).openRow() == row) {
                TemplateBlock nested = children.get(child++);
                block(nested, data, path);
                row = nested.closeRow() + 1;
            } else {
                emit(row++, data, path);
            }
        }
    }

    /**
     * Plans a row that uses a list's fields: once per item. An empty list keeps the row once with blank values.
     */
    private void table(int row, String listKey, TemplateData data) {
        // The block has no marker rows; it exists only to give the rows an iteration path.
        TemplateBlock table = new TemplateBlock(TemplateBlock.Type.EACH, listKey, row - 1, 0, row + 1, 0, List.of());
        List<?> items = data.listAt(listKey);
        if (items.isEmpty()) {
            emit(row, data.forEmptyTable(listKey), List.of(new Frame(table, 0)));
            return;
        }
        for (int i = 0; i < items.size(); i++) {
            emit(row, data.forTableRow(listKey, items.get(i)), List.of(new Frame(table, i)));
        }
    }

    /** Adds an output row. */
    private void emit(int templateRow, TemplateData data, List<Frame> path) {
        byTemplateRow.computeIfAbsent(templateRow, key -> new ArrayList<>()).add(rows.size());
        rows.add(new OutputRow(templateRow, data, path));
    }

    /** Returns the path with one more level. */
    private static List<Frame> append(List<Frame> path, Frame frame) {
        List<Frame> next = new ArrayList<>(path.size() + 1);
        next.addAll(path);
        next.add(frame);
        return List.copyOf(next);
    }

    /** Returns the number of output rows. */
    int size() {
        return rows.size();
    }

    /** Returns output row {@code k}. */
    OutputRow row(int k) {
        return rows.get(k);
    }

    /** Returns the output rows made from a template row, in order. */
    List<Integer> outputsOf(int templateRow) {
        return byTemplateRow.getOrDefault(templateRow, List.of());
    }

    /** Returns how far the rows below the template move. */
    private int shift() {
        return rows.size() - (lastTemplateRow + 1);
    }

    /**
     * Finds the first and last output rows made from a template row, as seen from another row. For each block the
     * two share, only the source's own iteration counts.
     *
     * @param templateRow the template row
     * @param source      iteration path of the row looking; empty to see every iteration
     * @return the first and last output rows, or {@code null} when there are none
     */
    int[] range(int templateRow, List<Frame> source) {
        List<Integer> outputs = byTemplateRow.get(templateRow);
        if (outputs == null) {
            return null;
        }
        List<Frame> chain = rows.get(outputs.get(0)).path();
        int shared = 0;
        while (shared < source.size() && shared < chain.size()
                && source.get(shared).block() == chain.get(shared).block()) {
            shared++;
        }
        int from = 0;
        int to = outputs.size();
        if (shared > 0) {
            from = bound(outputs, source, shared, false);
            to = bound(outputs, source, shared, true);
            if (from >= to) {
                return null;
            }
        }
        return new int[] {outputs.get(from), outputs.get(to - 1)};
    }

    /** Binary search for the first output whose leading path indices are at or after (or just after) the source's. */
    private int bound(List<Integer> outputs, List<Frame> source, int depth, boolean after) {
        int low = 0;
        int high = outputs.size();
        while (low < high) {
            int mid = (low + high) >>> 1;
            int cmp = compare(rows.get(outputs.get(mid)).path(), source, depth);
            if (cmp < 0 || (after && cmp == 0)) {
                low = mid + 1;
            } else {
                high = mid;
            }
        }
        return low;
    }

    /** Compares the first {@code depth} item indices of two paths. */
    private static int compare(List<Frame> path, List<Frame> source, int depth) {
        for (int i = 0; i < depth; i++) {
            int cmp = Integer.compare(path.get(i).index(), source.get(i).index());
            if (cmp != 0) {
                return cmp;
            }
        }
        return 0;
    }

    /**
     * Maps a range of template rows, seen from outside every block, such as a conditional formatting range.
     *
     * @param first first template row
     * @param last  last template row
     * @return the first and last output rows covered, or {@code null} when none are left
     */
    int[] mapRows(int first, int last) {
        AreaPtg area = new AreaPtg(first, last, 0, 0, false, false, false, false);
        Ptg mapped = map(area, List.of());
        if (mapped instanceof IntPtg) {
            return null;
        }
        return new int[] {area.getFirstRow(), area.getLastRow()};
    }

    /**
     * Maps a reference into the template sheet to the output rows. A relative row stays in the source's iteration;
     * a {@code $} row sees every iteration. A range covers every output row made from its rows, and a reference
     * with no output rows left becomes {@code 0}.
     *
     * @param reference a cell or range reference into the template sheet
     * @param source    iteration path of the formula's row; empty for a formula outside every block
     * @return the replacement, or {@code null} when the reference does not change
     */
    Ptg map(Ptg reference, List<Frame> source) {
        int shift = shift();
        if (reference instanceof RefPtgBase ref) {
            int row = ref.getRow();
            if (row > lastTemplateRow) {
                if (shift == 0) {
                    return null;
                }
                ref.setRow(moved(row, shift));
                return ref;
            }
            int[] range = range(row, ref.isRowRelative() ? source : List.of());
            if (range == null) {
                return new IntPtg(0);
            }
            if (range[0] == row) {
                return null;
            }
            ref.setRow(range[0]);
            return ref;
        }
        if (!(reference instanceof AreaPtgBase area)) {
            return null;
        }
        int first = area.getFirstRow();
        int last = area.getLastRow();
        boolean firstInside = first <= lastTemplateRow;
        boolean lastInside = last <= lastTemplateRow;
        int high = Math.min(last, lastTemplateRow);
        // Integer.valueOf on purpose: "cond ? Integer : int" would unbox a null edge and throw.
        Integer start = firstInside
                ? edge(first, high, area.isFirstRowRelative() ? source : List.of(), true)
                : Integer.valueOf(moved(first, shift));
        Integer end = lastInside
                ? edge(first, high, area.isLastRowRelative() ? source : List.of(), false)
                : Integer.valueOf(moved(last, shift));
        if (firstInside && start == null) {
            // Nothing of the template part is left: the range now starts where the rows below it went.
            start = lastInside ? edge(first, high, List.of(), true) : Integer.valueOf(size());
        }
        if (lastInside && end == null) {
            end = edge(first, high, List.of(), false);
        }
        if (start == null || end == null || start > end) {
            return new IntPtg(0);
        }
        if (start == first && end == last) {
            return null;
        }
        area.setFirstRow(start);
        area.setLastRow(end);
        return area;
    }

    /** Moves a row below the template; a whole-column end stays at the sheet's last row. */
    private static int moved(int row, int shift) {
        return row == MAX_ROW ? row : Math.min(MAX_ROW, row + shift);
    }

    /** Returns the first (or last) output row made from any template row from {@code low} to {@code high}. */
    private Integer edge(int low, int high, List<Frame> source, boolean first) {
        Integer best = null;
        for (int row = low; row <= high; row++) {
            int[] range = range(row, source);
            if (range == null) {
                continue;
            }
            int candidate = first ? range[0] : range[1];
            if (best == null || (first ? candidate < best : candidate > best)) {
                best = candidate;
            }
        }
        return best;
    }
}
