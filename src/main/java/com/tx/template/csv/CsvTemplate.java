package com.tx.template.csv;

import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Deque;
import java.util.List;
import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * A CSV template: the file as it should look, with placeholders where the values go. The syntax is the Excel
 * template's, line by line:
 * <ul>
 *     <li>{@code {{name}}}, {@code {{a.b}}} and {@code {{@root.name}}} are values; {@code {{name:format}}} formats a
 *     number ({@code 0.00}, {@code #,##0.00}) or a date ({@code yyyyMMdd}).</li>
 *     <li>A line with {@code {{list.field}}} is written once per item of the list, and not at all for an empty
 *     list.</li>
 *     <li>{@code {{#each list}}}, {@code {{#if x}}} and {@code {{#unless x}}}, each on a line of its own and closed
 *     by {@code {{/each}}}, {@code {{/if}}} or {@code {{/unless}}}, repeat or show the lines between them. Inside
 *     {@code #each}, {@code {{field}}} is the item's field. Blocks may be nested.</li>
 *     <li>Every other text is written as it is.</li>
 * </ul>
 * A placeholder must be a whole field, so that its value can be quoted when needed. Names ignore case.
 */
public final class CsvTemplate {

    private static final String PATH = "(?:@root\\.)?[A-Za-z_][A-Za-z0-9_]*(?:\\.[A-Za-z_][A-Za-z0-9_]*)*";
    private static final Pattern PATH_PATTERN = Pattern.compile(PATH);
    private static final Pattern OPEN = Pattern.compile("\\{\\{\\s*#(each|if|unless)(?:\\s+([^{}]*?))?\\s*}}");
    private static final Pattern CLOSE = Pattern.compile("\\{\\{\\s*/(each|if|unless)\\s*}}");
    private static final Pattern MARKER = Pattern.compile("\\{\\{\\s*[#/]");
    private static final Pattern PLACEHOLDER = Pattern.compile("\\{\\{([^{}]*)}}");

    /** What a block does with its lines. */
    public enum Kind {
        /** Repeats them once per item of a list. */
        EACH,
        /** Shows them when the value is true or not empty. */
        IF,
        /** Shows them when the value is false, empty or missing. */
        UNLESS;

        /** As in the template: {@code each}, {@code if}, {@code unless}. */
        public String word() {
            return name().toLowerCase(Locale.ROOT);
        }
    }

    /** A line of the file, or a block of them. */
    public sealed interface Part permits Line, Block {
    }

    /** @param number the line in the template, from 1 */
    public record Line(int number, List<Field> fields) implements Part {
    }

    /** @param number the line of the block's opening marker */
    public record Block(Kind kind, String path, int number, List<Part> parts) implements Part {

        /** The opening marker as it is written in the template. */
        public String marker() {
            return "{{#" + kind.word() + " " + path + "}}";
        }
    }

    /** A field of a line. */
    public sealed interface Field permits Text, Placeholder {
    }

    /** Fixed text, written as it is in the template, quotes included. */
    public record Text(String text) implements Field {
    }

    /** @param format {@code null} for none */
    public record Placeholder(String path, String format) implements Field {

        /** As it is written in the template. */
        @Override
        public String toString() {
            return "{{" + path + (format == null ? "" : ":" + format) + "}}";
        }
    }

    /**
     * A name the template uses: a placeholder, or the value a block opens on. For checking names against the data
     * that will be given before any is there.
     *
     * @param line   the line in the template, from 1
     * @param block  the kind of block this opens, {@code null} for a placeholder
     * @param format {@code null} for none, and for blocks
     * @param within the paths of the {@code #each} blocks around it, outermost first: inside one a name may be a
     *               field of the item
     */
    public record Use(int line, Kind block, String path, String format, List<String> within) {

        /** As it is written in the template. */
        @Override
        public String toString() {
            return block != null ? "{{#" + block.word() + " " + path + "}}" : new Placeholder(path, format).toString();
        }
    }

    private final char delimiter;
    private final List<Part> parts;
    private final List<String> problems;
    private final List<Use> uses;

    private CsvTemplate(char delimiter, List<Part> parts, List<String> problems, List<Use> uses) {
        this.delimiter = delimiter;
        this.parts = List.copyOf(parts);
        this.problems = List.copyOf(problems);
        this.uses = List.copyOf(uses);
    }

    /** Never fails: what is wrong with the template is in {@link #problems()}. */
    public static CsvTemplate parse(String text, char delimiter) {
        return new Parser(delimiter).parse(text);
    }

    /** The delimiter the template was read with. */
    public char delimiter() {
        return delimiter;
    }

    public List<Part> parts() {
        return parts;
    }

    /** What is wrong with the template, whatever the data, each starting with {@code line N:}. Empty if nothing. */
    public List<String> problems() {
        return problems;
    }

    /** Every name the template uses, in the order written. */
    public List<Use> uses() {
        return uses;
    }

    /** Reads the template line by line. */
    private static final class Parser {

        private final char delimiter;
        private final List<Part> top = new ArrayList<>();
        private final List<String> problems = new ArrayList<>();
        private final List<Use> uses = new ArrayList<>();
        /** The blocks open at the current line, innermost first. */
        private final Deque<OpenBlock> open = new ArrayDeque<>();

        Parser(char delimiter) {
            this.delimiter = delimiter;
        }

        CsvTemplate parse(String text) {
            String[] lines = text.split("\n", -1);
            int count = lines.length;
            if (count > 0 && lines[count - 1].isEmpty()) {
                count--; // the line break at the end of the last line
            }
            for (int i = 0; i < count; i++) {
                String line = lines[i].endsWith("\r") ? lines[i].substring(0, lines[i].length() - 1) : lines[i];
                parseLine(i + 1, line);
            }
            while (!open.isEmpty()) {
                OpenBlock block = open.peek();
                problems.add("line " + block.number + ": " + block.marker() + " has no {{/" + block.kind.word() + "}}");
                close();
            }
            if (count == 0) {
                problems.add("the template is empty");
            }
            return new CsvTemplate(delimiter, top, problems, uses);
        }

        private void parseLine(int number, String line) {
            String trimmed = line.strip();
            Matcher opening = OPEN.matcher(trimmed);
            if (opening.matches()) {
                Kind kind = Kind.valueOf(opening.group(1).toUpperCase(Locale.ROOT));
                String path = opening.group(2) == null ? "" : opening.group(2);
                if (!PATH_PATTERN.matcher(path).matches()) {
                    problems.add("line " + number + ": {{#" + kind.word() + (path.isEmpty() ? "" : " " + path)
                            + "}} needs a name such as list, order.lines or @root.list");
                } else {
                    uses.add(new Use(number, kind, path, null, eachPaths()));
                }
                open.push(new OpenBlock(kind, path, number));
                return;
            }
            Matcher closing = CLOSE.matcher(trimmed);
            if (closing.matches()) {
                Kind kind = Kind.valueOf(closing.group(1).toUpperCase(Locale.ROOT));
                if (open.isEmpty()) {
                    problems.add("line " + number + ": {{/" + kind.word() + "}} without {{#" + kind.word() + "}}");
                } else if (open.peek().kind != kind) {
                    OpenBlock block = open.peek();
                    problems.add("line " + number + ": {{/" + kind.word() + "}} closes " + block.marker() + " of line "
                            + block.number + "; close it with {{/" + block.kind.word() + "}}");
                    close();
                } else {
                    close();
                }
                return;
            }
            if (MARKER.matcher(line).find()) {
                problems.add("line " + number + ": a block marker such as {{#each list}} or {{/each}} must be on a line of"
                        + " its own");
                return;
            }
            Line parsed = new Line(number, fields(number, line));
            (open.isEmpty() ? top : open.peek().parts).add(parsed);
        }

        private void close() {
            OpenBlock block = open.pop();
            (open.isEmpty() ? top : open.peek().parts).add(new Block(block.kind, block.path, block.number,
                    List.copyOf(block.parts)));
        }

        /** The paths of the open {@code #each} blocks, outermost first. */
        private List<String> eachPaths() {
            List<String> paths = new ArrayList<>();
            open.descendingIterator().forEachRemaining(block -> {
                if (block.kind == Kind.EACH) {
                    paths.add(block.path);
                }
            });
            return paths;
        }

        private List<Field> fields(int number, String line) {
            List<Field> fields = new ArrayList<>();
            int i = 0;
            int length = line.length();
            while (true) {
                int start = i;
                if (i < length && line.charAt(i) == '"') {
                    i = closingQuote(line, i + 1);
                    if (i < 0) {
                        problems.add("line " + number + ": a quote is not closed; a field can't go over several lines");
                        return fields;
                    }
                    if (i < length && line.charAt(i) != delimiter) {
                        problems.add("line " + number + ": text after a closing quote; write \"\" for a quote inside quotes");
                        return fields;
                    }
                } else {
                    while (i < length && line.charAt(i) != delimiter) {
                        // A format may hold the delimiter, as in {{amount:#,##0.00}}.
                        int placeholderEnd = line.startsWith("{{", i) ? line.indexOf("}}", i + 2) : -1;
                        i = placeholderEnd >= 0 ? placeholderEnd + 2 : i + 1;
                    }
                }
                fields.add(field(number, line.substring(start, i)));
                if (i >= length) {
                    return fields;
                }
                i++; // the delimiter
            }
        }

        /** Just past the quote that closes the field, or -1. */
        private static int closingQuote(String line, int i) {
            while (i < line.length()) {
                if (line.charAt(i) == '"') {
                    if (i + 1 < line.length() && line.charAt(i + 1) == '"') {
                        i += 2;
                        continue;
                    }
                    return i + 1;
                }
                i++;
            }
            return -1;
        }

        private Field field(int number, String text) {
            if (!text.contains("{{") && !text.contains("}}")) {
                return new Text(text);
            }
            Matcher whole = PLACEHOLDER.matcher(text);
            if (!whole.matches()) {
                problems.add("line " + number + ": '" + text + "': a placeholder must be the whole field, without other"
                        + " text or quotes around it; values are quoted when they need it");
                return new Text(text);
            }
            String inside = whole.group(1);
            int colon = inside.indexOf(':');
            String path = (colon < 0 ? inside : inside.substring(0, colon)).strip();
            String format = colon < 0 ? null : inside.substring(colon + 1);
            if (!PATH_PATTERN.matcher(path).matches() || format != null && format.isBlank()) {
                problems.add("line " + number + ": '" + text + "' is not a placeholder; write {{name}}, {{list.field}}"
                        + " or {{name:format}}");
                return new Text(text);
            }
            Placeholder placeholder = new Placeholder(path, format);
            if (format != null && !CsvValues.isNumberFormat(format) && !CsvValues.isDateFormat(format, false)) {
                problems.add("line " + number + ": " + placeholder + ": '" + format + "' is neither a number format such"
                        + " as 0.00 nor a date format such as yyyy-MM-dd");
            }
            uses.add(new Use(number, null, path, format, eachPaths()));
            return placeholder;
        }
    }

    /** A block whose end has not been read yet. */
    private static final class OpenBlock {

        private final Kind kind;
        private final String path;
        private final int number;
        private final List<Part> parts = new ArrayList<>();

        OpenBlock(Kind kind, String path, int number) {
            this.kind = kind;
            this.path = path;
            this.number = number;
        }

        String marker() {
            return "{{#" + kind.word() + " " + path + "}}";
        }
    }
}
