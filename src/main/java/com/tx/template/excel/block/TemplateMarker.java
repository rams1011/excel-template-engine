package com.tx.template.excel.block;

import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * A block command that fills a whole cell: {@code {{#each path}}}, {@code {{#if path}}}, {@code {{#unless path}}}
 * or the matching close marker.
 *
 * @param kind   which command, open or close
 * @param path   data path of an open marker; empty for a close marker
 * @param row    zero-based row of the cell
 * @param column zero-based column of the cell
 */
public record TemplateMarker(Kind kind, String path, int row, int column) {

    private static final Pattern OPEN = Pattern.compile(
            "^\\{\\{\\s*#(each|if|unless)\\s+((?:@root\\.)?[A-Za-z_][A-Za-z0-9_]*(?:\\.[A-Za-z_][A-Za-z0-9_]*)*)\\s*}}$");
    private static final Pattern CLOSE = Pattern.compile("^\\{\\{\\s*/(each|if|unless)\\s*}}$");

    /** The block commands, each as an open and a close marker. */
    public enum Kind {
        EACH_OPEN,
        IF_OPEN,
        UNLESS_OPEN,
        EACH_CLOSE,
        IF_CLOSE,
        UNLESS_CLOSE
    }

    /**
     * Tells whether this marker opens a block.
     *
     * @return {@code true} for an open marker
     */
    public boolean isOpen() {
        return kind == Kind.EACH_OPEN || kind == Kind.IF_OPEN || kind == Kind.UNLESS_OPEN;
    }

    /**
     * Tells whether this marker is an {@code each} command.
     *
     * @return {@code true} for {@code #each} and {@code /each}
     */
    public boolean isEach() {
        return kind == Kind.EACH_OPEN || kind == Kind.EACH_CLOSE;
    }

    /**
     * Returns the command word, which an open and its close marker share.
     *
     * @return {@code each}, {@code if} or {@code unless}
     */
    public String word() {
        return switch (kind) {
            case EACH_OPEN, EACH_CLOSE -> "each";
            case IF_OPEN, IF_CLOSE -> "if";
            case UNLESS_OPEN, UNLESS_CLOSE -> "unless";
        };
    }

    /**
     * Reads a cell's text as a block marker.
     *
     * @param text   the cell's text
     * @param row    zero-based row of the cell
     * @param column zero-based column of the cell
     * @return the marker, or {@code null} when the trimmed text is not exactly one block command
     */
    public static TemplateMarker parse(String text, int row, int column) {
        if (text == null) {
            return null;
        }
        String trimmed = text.trim();
        Matcher open = OPEN.matcher(trimmed);
        if (open.matches()) {
            Kind kind = switch (open.group(1)) {
                case "each" -> Kind.EACH_OPEN;
                case "if" -> Kind.IF_OPEN;
                default -> Kind.UNLESS_OPEN;
            };
            return new TemplateMarker(kind, open.group(2), row, column);
        }
        Matcher close = CLOSE.matcher(trimmed);
        if (close.matches()) {
            Kind kind = switch (close.group(1)) {
                case "each" -> Kind.EACH_CLOSE;
                case "if" -> Kind.IF_CLOSE;
                default -> Kind.UNLESS_CLOSE;
            };
            return new TemplateMarker(kind, "", row, column);
        }
        return null;
    }
}
