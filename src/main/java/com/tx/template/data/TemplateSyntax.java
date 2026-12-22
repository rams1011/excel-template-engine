package com.tx.template.data;

import java.util.ArrayList;
import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/** The syntax that Excel and CSV templates share: names, placeholders and block markers. */
public final class TemplateSyntax {

    private static final String PATH = "(?:@root\\.)?[A-Za-z_][A-Za-z0-9_]*(?:\\.[A-Za-z_][A-Za-z0-9_]*)*";
    private static final Pattern PATH_PATTERN = Pattern.compile(PATH);
    private static final Pattern PLACEHOLDER = Pattern.compile("\\{\\{\\s*(" + PATH + ")\\s*(?::([^{}]*))?}}");
    private static final Pattern BRACES = Pattern.compile("\\{\\{([^{}]*)}}");
    private static final Pattern OPEN = Pattern.compile("\\{\\{\\s*#(each|if|unless)(?:\\s+([^{}]*?))?\\s*}}");
    private static final Pattern CLOSE = Pattern.compile("\\{\\{\\s*/(each|if|unless)\\s*}}");
    private static final Pattern NOT_CLOSED = Pattern.compile("\\{\\{\\s*[#/@A-Za-z_]");

    private TemplateSyntax() {
    }

    /** Tells whether text is a valid name, such as {@code dwp.COMPANY_CD} or {@code @root.REPORT_YEAR}. */
    public static boolean isPath(String text) {
        return PATH_PATTERN.matcher(text).matches();
    }

    /** Returns a matcher that finds the valid placeholders in text: group 1 is the path, group 2 the format. */
    public static Matcher placeholders(String text) {
        return PLACEHOLDER.matcher(text);
    }

    /** Returns a matcher that finds everything in double braces, valid or not: group 1 is what is inside. */
    public static Matcher braces(String text) {
        return BRACES.matcher(text);
    }

    /** Returns a matcher for a whole open marker: group 1 is the word, group 2 the name, which may be wrong or missing. */
    public static Matcher openMarker(String text) {
        return OPEN.matcher(text);
    }

    /** Returns a matcher for a whole close marker: group 1 is the word. */
    public static Matcher closeMarker(String text) {
        return CLOSE.matcher(text);
    }

    /** Returns the mistake of an open marker without a valid name. */
    public static String needsName(String word, String name) {
        return "{{#" + word + (name == null || name.isEmpty() ? "" : " " + name)
                + "}} needs a name such as dwp, dwp.surcharge or @root.dwp";
    }

    /** Returns the mistake of a placeholder without a valid name or format. */
    public static String notAPlaceholder(String text) {
        return "'" + text + "' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}";
    }

    /**
     * Finds what looks like a misspelt placeholder or marker in a cell or header, where it would stay in the report
     * as text. Braces without a letter in the place of the name, such as {@code {{ 12:30 }}}, are ordinary text.
     *
     * @param text   the text
     * @param inCell whether the text is a whole cell, the only place for a marker
     * @return each mistake; empty when there are none
     */
    public static List<String> mistakes(String text, boolean inCell) {
        List<String> mistakes = new ArrayList<>();
        Matcher braces = BRACES.matcher(text);
        while (braces.find()) {
            String inside = braces.group(1).strip();
            if (inside.startsWith("#") || inside.startsWith("/")) {
                markerMistake(braces.group(), inCell && text.strip().equals(braces.group()), mistakes);
                continue;
            }
            String name = inside.split(":", 2)[0].strip();
            if (!isPath(name) && name.chars().anyMatch(Character::isLetter)) {
                mistakes.add(notAPlaceholder(braces.group()));
            }
        }
        if (NOT_CLOSED.matcher(BRACES.matcher(text).replaceAll("")).find()) {
            mistakes.add("'" + text.strip() + "' has a {{ without its }}");
        }
        return mistakes;
    }

    /** Adds the mistake of a marker, if it has one. */
    private static void markerMistake(String marker, boolean alone, List<String> mistakes) {
        Matcher open = OPEN.matcher(marker);
        if (open.matches()) {
            if (open.group(2) == null || !isPath(open.group(2))) {
                mistakes.add(needsName(open.group(1), open.group(2)));
                return;
            }
        } else if (!CLOSE.matcher(marker).matches()) {
            mistakes.add("'" + marker + "' is not a block marker; write {{#each list}}, {{#if name}} or {{#unless name}},"
                    + " and {{/each}}, {{/if}} or {{/unless}}");
            return;
        }
        if (!alone) {
            mistakes.add(marker + " must be alone in its cell");
        }
    }
}
