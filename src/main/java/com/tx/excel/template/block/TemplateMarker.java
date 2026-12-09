package com.tx.excel.template.block;

import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * A visible block command occupying a whole cell: {@code {{#each path}}}, {@code {{#if path}}},
 * {@code {{#unless path}}}, or the matching {@code {{/each}}}, {@code {{/if}}}, {@code {{/unless}}}.
 */
public record TemplateMarker(Kind kind, String path, int row, int column) {

    private static final Pattern OPEN = Pattern.compile(
            "^\\{\\{\\s*#(each|if|unless)\\s+((?:@root\\.)?[A-Za-z_][A-Za-z0-9_]*(?:\\.[A-Za-z_][A-Za-z0-9_]*)*)\\s*}}$");
    private static final Pattern CLOSE = Pattern.compile("^\\{\\{\\s*/(each|if|unless)\\s*}}$");

    public enum Kind {
        EACH_OPEN,
        IF_OPEN,
        UNLESS_OPEN,
        EACH_CLOSE,
        IF_CLOSE,
        UNLESS_CLOSE
    }

    public boolean isOpen() {
        return kind == Kind.EACH_OPEN || kind == Kind.IF_OPEN || kind == Kind.UNLESS_OPEN;
    }

    public boolean isEach() {
        return kind == Kind.EACH_OPEN || kind == Kind.EACH_CLOSE;
    }

    /** The command word: {@code each}, {@code if} or {@code unless}. An open and a close pair up when it matches. */
    public String word() {
        return switch (kind) {
            case EACH_OPEN, EACH_CLOSE -> "each";
            case IF_OPEN, IF_CLOSE -> "if";
            case UNLESS_OPEN, UNLESS_CLOSE -> "unless";
        };
    }

    /** Returns a marker when {@code text} is exactly one block command (after trim); otherwise {@code null}. */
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
