package com.tx.excel.template.block;

import com.tx.excel.template.data.ExcelTemplateData;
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
 * The final layout of one sheet, worked out before the sheet is touched, and the mapping from template
 * rows to output rows that formulas, merged cells, conditional formatting and comments go through.
 *
 * <p>The template's rows {@code 0..lastRow} become output rows {@code 0..size()-1}, top to bottom:
 * ordinary rows once, {@code #each} bodies once per item, true {@code #if} bodies once, one-row list
 * tables once per item; marker rows disappear. Rows past the template move down by
 * {@code size() - (lastRow + 1)}.</p>
 *
 * <p>Each output row remembers its template row and its iteration path: one {@link Frame} per enclosing
 * block, outermost first. Rows are generated depth-first, so output order is the lexicographic order of
 * the paths' indices; all output rows of one template row that share the first {@code d} indices are
 * therefore contiguous, which lets {@link #range} answer by binary search.</p>
 */
final class RowPlan {

    private static final int MAX_ROW = SpreadsheetVersion.EXCEL2007.getLastRowIndex();

    /** One level of iteration: which block, and which item of it ({@code 0} for a true {@code #if}). */
    record Frame(TemplateBlock block, int index) {
    }

    /** One generated row: the template row it copies, the data it is filled with, and its iteration path. */
    record OutputRow(int templateRow, ExcelTemplateData data, List<Frame> path) {
    }

    private final int lastTemplateRow;
    private final List<OutputRow> rows = new ArrayList<>();
    private final Map<Integer, List<Integer>> byTemplateRow = new HashMap<>();

    private RowPlan(int lastTemplateRow) {
        this.lastTemplateRow = lastTemplateRow;
    }

    /**
     * Plans a whole sheet: {@code blocks} are its top-level blocks, {@code tables} maps the template rows
     * outside blocks that are one-row list tables to their list key.
     */
    static RowPlan of(int lastRow, List<TemplateBlock> blocks, Map<Integer, String> tables, ExcelTemplateData data) {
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

    private void block(TemplateBlock block, ExcelTemplateData data, List<Frame> path) {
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

    /** Emits body rows in order, descending into child blocks where their open marker sits. */
    private void body(TemplateBlock block, ExcelTemplateData data, List<Frame> path) {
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
     * A one-row list table: the row once per item. An empty list keeps the row once, with the list's
     * placeholders blank, so the table header is not left dangling.
     */
    private void table(int row, String listKey, ExcelTemplateData data) {
        // Marker rows are virtual here: only the block's identity matters, for iteration paths.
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

    private void emit(int templateRow, ExcelTemplateData data, List<Frame> path) {
        byTemplateRow.computeIfAbsent(templateRow, key -> new ArrayList<>()).add(rows.size());
        rows.add(new OutputRow(templateRow, data, path));
    }

    private static List<Frame> append(List<Frame> path, Frame frame) {
        List<Frame> next = new ArrayList<>(path.size() + 1);
        next.addAll(path);
        next.add(frame);
        return List.copyOf(next);
    }

    int size() {
        return rows.size();
    }

    OutputRow row(int k) {
        return rows.get(k);
    }

    /** Output rows generated from {@code templateRow}, in order. */
    List<Integer> outputsOf(int templateRow) {
        return byTemplateRow.getOrDefault(templateRow, List.of());
    }

    /** How far rows below the template move. */
    private int shift() {
        return rows.size() - (lastTemplateRow + 1);
    }

    /**
     * First and last output rows generated from {@code templateRow} as seen from {@code source}: only the
     * iteration {@code source} is in, for every block the two share; all iterations of the others. A source
     * outside every block (empty path) sees them all. Returns {@code null} when there are none.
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

    /** First index whose leading {@code depth} indices compare {@code >=} (or {@code >} when {@code after}) to {@code source}'s. */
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
     * Rows {@code first..last} of the template seen from outside every block, for ranges such as
     * conditional formatting: the output rows they now cover, or {@code null} when nothing is left.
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
     * Maps one template-sheet reference to the output layout, as seen from {@code source}.
     *
     * <ul>
     *   <li>A relative row maps within {@code source}'s iteration; a {@code $}-anchored row is seen from
     *   outside, so it reaches every iteration ({@code SUM($C$5:C5)} keeps running from the first item).</li>
     *   <li>A range end maps to the first (start) or last (end) output row it covers, so a total over a
     *   repeated row covers every generated row. Rows below the template move down with it.</li>
     *   <li>A single cell with several output rows maps to the first. A reference left with no output rows
     *   (empty list, false {@code #if}, a marker row) becomes {@code 0}; a range that kept some rows is
     *   trimmed to them.</li>
     * </ul>
     *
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

    /** Rows past the template move with it; a whole-column end stays at the sheet's last row. */
    private static int moved(int row, int shift) {
        return row == MAX_ROW ? row : Math.min(MAX_ROW, row + shift);
    }

    /** The first (or last) output row generated from any template row in {@code low..high}. */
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
