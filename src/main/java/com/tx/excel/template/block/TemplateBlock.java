package com.tx.excel.template.block;

import java.util.List;

/**
 * Parsed region between an open marker row and its matching close row. {@link #bodyStart()} through
 * {@link #bodyEnd()} are the template rows repeated or dropped during expansion; nested blocks are
 * stored in {@link #children()}, top to bottom.
 */
final class TemplateBlock {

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

    Type type() {
        return type;
    }

    String path() {
        return path;
    }

    int openRow() {
        return openRow;
    }

    int openColumn() {
        return openColumn;
    }

    int closeRow() {
        return closeRow;
    }

    int closeColumn() {
        return closeColumn;
    }

    List<TemplateBlock> children() {
        return children;
    }

    int bodyStart() {
        return openRow + 1;
    }

    int bodyEnd() {
        return closeRow - 1;
    }

}
