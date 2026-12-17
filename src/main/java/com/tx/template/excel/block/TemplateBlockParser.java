package com.tx.template.excel.block;

import com.tx.template.exception.TemplateSyntaxException;
import com.tx.template.excel.poi.PlaceholderRenderer;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellReference;

import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Deque;
import java.util.List;

/**
 * Finds the block markers in a sheet and pairs them into a tree of blocks. Only the first marker in a row counts.
 */
final class TemplateBlockParser {

    private TemplateBlockParser() {
    }

    /**
     * Finds the blocks in a whole sheet.
     *
     * @param sheet the template sheet; may be {@code null}
     * @return the top-level blocks, top to bottom
     * @throws TemplateSyntaxException if the markers do not pair up
     */
    static List<TemplateBlock> parse(Sheet sheet) {
        if (sheet == null || sheet.getPhysicalNumberOfRows() == 0) {
            return List.of();
        }
        return parse(sheet, sheet.getFirstRowNum(), sheet.getLastRowNum());
    }

    /**
     * Finds the blocks in a range of rows.
     *
     * @param sheet   the template sheet
     * @param fromRow first zero-based row to scan
     * @param toRow   last zero-based row to scan
     * @return the top-level blocks, top to bottom
     * @throws TemplateSyntaxException if the markers do not pair up
     */
    static List<TemplateBlock> parse(Sheet sheet, int fromRow, int toRow) {
        List<TemplateMarker> markers = scan(sheet, fromRow, toRow);
        return tree(markers);
    }

    /**
     * Finds the first block marker in a row.
     *
     * @param row the row; may be {@code null}
     * @return the marker, or {@code null} when the row has none
     */
    static TemplateMarker markerInRow(Row row) {
        if (row == null) {
            return null;
        }
        for (Cell cell : row) {
            TemplateMarker marker = TemplateMarker.parse(
                    PlaceholderRenderer.cellText(cell), row.getRowNum(), cell.getColumnIndex());
            if (marker != null) {
                return marker;
            }
        }
        return null;
    }

    /** Collects the marker of each row in the range, top to bottom. */
    private static List<TemplateMarker> scan(Sheet sheet, int fromRow, int toRow) {
        List<TemplateMarker> markers = new ArrayList<>();
        if (sheet == null || toRow < fromRow) {
            return markers;
        }
        for (int r = fromRow; r <= toRow; r++) {
            TemplateMarker marker = markerInRow(sheet.getRow(r));
            if (marker != null) {
                markers.add(marker);
            }
        }
        return markers;
    }

    /** Pairs open and close markers with a stack; a nested block becomes a child of the innermost open one. */
    private static List<TemplateBlock> tree(List<TemplateMarker> markers) {
        List<TemplateBlock> roots = new ArrayList<>();
        Deque<Frame> stack = new ArrayDeque<>();
        for (TemplateMarker marker : markers) {
            if (marker.isOpen()) {
                stack.push(new Frame(marker));
                continue;
            }
            if (stack.isEmpty()) {
                throw new TemplateSyntaxException("Unexpected " + closerLabel(marker) + " at " + cellName(marker));
            }
            Frame frame = stack.pop();
            if (!frame.marker.word().equals(marker.word())) {
                throw new TemplateSyntaxException(
                        "Unbalanced " + openerLabel(frame.marker) + " at " + cellName(frame.marker)
                                + " closed by " + closerLabel(marker) + " at " + cellName(marker));
            }
            TemplateBlock block = new TemplateBlock(
                    TemplateBlock.Type.valueOf(frame.marker.word().toUpperCase(java.util.Locale.ROOT)),
                    frame.marker.path(),
                    frame.marker.row(),
                    frame.marker.column(),
                    marker.row(),
                    marker.column(),
                    frame.children);
            if (stack.isEmpty()) {
                roots.add(block);
            } else {
                stack.peek().children.add(block);
            }
        }
        if (!stack.isEmpty()) {
            TemplateMarker open = stack.peek().marker;
            throw new TemplateSyntaxException("Unclosed " + openerLabel(open) + " at " + cellName(open));
        }
        return roots;
    }

    /** Returns the open marker's text for messages, such as {@code {{#each}}}. */
    private static String openerLabel(TemplateMarker marker) {
        return "{{#" + marker.word() + "}}";
    }

    /** Returns the close marker's text for messages, such as {@code {{/each}}}. */
    private static String closerLabel(TemplateMarker marker) {
        return "{{/" + marker.word() + "}}";
    }

    /** Returns the marker's cell name, such as {@code B7}. */
    private static String cellName(TemplateMarker marker) {
        return CellReference.convertNumToColString(marker.column()) + (marker.row() + 1);
    }

    /** An open marker and the blocks found inside it so far. */
    private static final class Frame {
        private final TemplateMarker marker;
        private final List<TemplateBlock> children = new ArrayList<>();

        private Frame(TemplateMarker marker) {
            this.marker = marker;
        }
    }
}
