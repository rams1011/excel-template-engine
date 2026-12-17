package com.tx.template.excel.block;

import java.util.List;

/**
 * The rows between an open marker and its close marker. The body rows are repeated or dropped when the sheet
 * is laid out; nested blocks are its children, top to bottom.
 */
final class TemplateBlock {

    /** The kinds of block. */
    enum Type {
        EACH,
        IF,
        /** Rows shown only when the value is false, empty or missing. */
        UNLESS
    }

    private final Type type;
    private final String path;
    private final int openRow;
    private final int openColumn;
    private final int closeRow;
    private final int closeColumn;
    private final List<TemplateBlock> children;

    /**
     * Creates a block.
     *
     * @param type        kind of block
     * @param path        data path the block uses
     * @param openRow     zero-based row of the open marker
     * @param openColumn  zero-based column of the open marker
     * @param closeRow    zero-based row of the close marker
     * @param closeColumn zero-based column of the close marker
     * @param children    nested blocks, top to bottom; may be {@code null}
     */
    TemplateBlock(
            Type type,
            String path,
            int openRow,
            int openColumn,
            int closeRow,
            int closeColumn,
            List<TemplateBlock> children) {
        this.type = type;
        this.path = path;
        this.openRow = openRow;
        this.openColumn = openColumn;
        this.closeRow = closeRow;
        this.closeColumn = closeColumn;
        this.children = children == null ? List.of() : List.copyOf(children);
    }

    /** Returns the kind of block. */
    Type type() {
        return type;
    }

    /** Returns the data path the block uses. */
    String path() {
        return path;
    }

    /** Returns the row of the open marker. */
    int openRow() {
        return openRow;
    }

    /** Returns the column of the open marker. */
    int openColumn() {
        return openColumn;
    }

    /** Returns the row of the close marker. */
    int closeRow() {
        return closeRow;
    }

    /** Returns the column of the close marker. */
    int closeColumn() {
        return closeColumn;
    }

    /** Returns the nested blocks, top to bottom. */
    List<TemplateBlock> children() {
        return children;
    }

    /** Returns the first row of the body, just below the open marker. */
    int bodyStart() {
        return openRow + 1;
    }

    /** Returns the last row of the body, just above the close marker. */
    int bodyEnd() {
        return closeRow - 1;
    }

}
