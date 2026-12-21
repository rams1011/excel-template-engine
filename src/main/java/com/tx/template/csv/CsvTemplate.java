package com.tx.template.csv;

import com.tx.template.data.ValueFormats;

import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Deque;
import java.util.List;
import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * A parsed CSV template: the file as it should look, with placeholders such as {@code {{name}}} or
 * {@code {{name:0.00}}}, alone in a field or with text around them. A line that uses a list's fields is written once per item, and
 * {@code #each}, {@code #if} and {@code #unless} blocks, each marker on a line of its own, repeat or show lines.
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

        /**
         * Returns the word used in the template.
         *
         * @return {@code each}, {@code if} or {@code unless}
         */
        public String word() {
            return name().toLowerCase(Locale.ROOT);
        }
    }

    /** A line of the file, or a block of them. */
    public sealed interface Part permits Line, Block {
    }

    /**
     * A line of the file.
     *
     * @param number the line in the template, from 1
     * @param fields the line's fields
     */
    public record Line(int number, List<Field> fields) implements Part {
    }

    /**
     * A block of lines.
     *
     * @param kind   what the block does with its lines
     * @param path   the value the block uses
     * @param number the line of the block's open marker, from 1
     * @param parts  the lines and blocks inside it
     */
    public record Block(Kind kind, String path, int number, List<Part> parts) implements Part {

        /**
         * Returns the open marker as written in the template.
         *
         * @return the marker, such as {@code {{#each dwp}}}
         */
        public String marker() {
            return "{{#" + kind.word() + " " + path + "}}";
        }
    }

    /** A field of a line. */
    public sealed interface Field permits Text, Placeholder, Mixed {
    }

    /**
     * Fixed text, written as it is in the template, quotes included.
     *
     * @param text the field's text
     */
    public record Text(String text) implements Field {
    }

    /**
     * A value.
     *
     * @param path   dotted path of the value
     * @param format number or date format, or {@code null} for none
     */
    public record Placeholder(String path, String format) implements Field {

        @Override
        public String toString() {
            return "{{" + path + (format == null ? "" : ":" + format) + "}}";
        }
    }

    /**
     * Text with placeholders in it, such as {@code Run Date: {{RUN_TIMESTAMP}}}.
     *
     * @param pieces the texts, without the quotes around the field, and the placeholders, in the order written
     * @param quoted whether the field is in quotes in the template, and so in the file
     */
    public record Mixed(List<Field> pieces, boolean quoted) implements Field {

        /** Copies the pieces. */
        public Mixed {
            pieces = List.copyOf(pieces);
        }
    }

    /**
     * A name the template uses, for checking names before there is data.
     *
     * @param line   the line in the template, from 1
     * @param block  the kind of block this opens, or {@code null} for a placeholder
     * @param path   the name's dotted path
     * @param format the placeholder's format, or {@code null} for none and for blocks
     * @param within paths of the {@code #each} blocks around it, outermost first
     */
    public record Use(int line, Kind block, String path, String format, List<String> within) {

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

    /**
     * Parses a template. It never fails: mistakes are listed in {@link #problems()}.
     *
     * @param text      the template's text
     * @param delimiter the character between fields
     * @return the parsed template
     */
    public static CsvTemplate parse(String text, char delimiter) {
        return new Parser(delimiter).parse(text);
    }

    /** Returns the delimiter the template was read with. */
    public char delimiter() {
        return delimiter;
    }

    /** Returns the template's lines and blocks, top to bottom. */
    public List<Part> parts() {
        return parts;
    }

    /**
     * Returns the template's mistakes, whatever the data.
     *
     * @return each mistake, starting with {@code line N:}; empty when there are none
     */
    public List<String> problems() {
        return problems;
    }

    /** Returns every name the template uses, in the order written. */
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

        /** Creates a parser for a delimiter. */
        Parser(char delimiter) {
            this.delimiter = delimiter;
        }

        /** Parses the whole text and reports blocks that are not closed. */
        CsvTemplate parse(String text) {
            String[] lines = text.split("\n", -1);
            int count = lines.length;
            if (count > 0 && lines[count - 1].isEmpty()) {
                count--; // The line break at the end of the last line.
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

        /** Parses one line: an open marker, a close marker or a line of fields. */
        private void parseLine(int number, String line) {
            String trimmed = line.strip();
            Matcher opening = OPEN.matcher(trimmed);
            if (opening.matches()) {
                Kind kind = Kind.valueOf(opening.group(1).toUpperCase(Locale.ROOT));
                String path = opening.group(2) == null ? "" : opening.group(2);
                if (!PATH_PATTERN.matcher(path).matches()) {
                    problems.add("line " + number + ": {{#" + kind.word() + (path.isEmpty() ? "" : " " + path)
                            + "}} needs a name such as dwp, dwp.surcharge or @root.dwp");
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

        /** Closes the innermost open block and adds it to its parent. */
        private void close() {
            OpenBlock block = open.pop();
            (open.isEmpty() ? top : open.peek().parts).add(new Block(block.kind, block.path, block.number,
                    List.copyOf(block.parts)));
        }

        /** Returns the paths of the open {@code #each} blocks, outermost first. */
        private List<String> eachPaths() {
            List<String> paths = new ArrayList<>();
            open.descendingIterator().forEachRemaining(block -> {
                if (block.kind == Kind.EACH) {
                    paths.add(block.path);
                }
            });
            return paths;
        }

        /** Splits a line into fields, keeping quoted fields and formats that contain the delimiter whole. */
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
                i++; // Skip the delimiter.
            }
        }

        /** Returns the index just past the quote that closes the field, or -1 when there is none. */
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

        /** Reads one field as fixed text, a placeholder or both, recording mistakes. */
        private Field field(int number, String text) {
            if (!text.contains("{{") && !text.contains("}}")) {
                return new Text(text);
            }
            boolean quoted = text.startsWith("\"");
            String content = quoted ? text.substring(1, text.length() - 1).replace("\"\"", "\"") : text;
            List<Field> pieces = new ArrayList<>();
            Matcher matcher = PLACEHOLDER.matcher(content);
            int end = 0;
            while (matcher.find()) {
                addText(number, text, content.substring(end, matcher.start()), pieces);
                pieces.add(placeholder(number, matcher.group(), matcher.group(1)));
                end = matcher.end();
            }
            addText(number, text, content.substring(end), pieces);
            return pieces.size() == 1 && !quoted ? pieces.get(0) : new Mixed(pieces, quoted);
        }

        /** Adds the text between placeholders, which must not hold what is left of a broken one. */
        private void addText(int number, String field, String text, List<Field> pieces) {
            if (text.contains("{{") || text.contains("}}")) {
                problems.add("line " + number + ": '" + field + "' has a {{ or }} that is not part of a placeholder; write"
                        + " {{name}}, {{list.field}} or {{name:format}}");
            }
            if (!text.isEmpty()) {
                pieces.add(new Text(text));
            }
        }

        /** Reads a placeholder, recording mistakes. */
        private Field placeholder(int number, String text, String inside) {
            int colon = inside.indexOf(':');
            String path = (colon < 0 ? inside : inside.substring(0, colon)).strip();
            String format = colon < 0 ? null : inside.substring(colon + 1);
            if (!PATH_PATTERN.matcher(path).matches() || format != null && format.isBlank()) {
                problems.add("line " + number + ": '" + text + "' is not a placeholder; write {{name}}, {{list.field}}"
                        + " or {{name:format}}");
                return new Text(text);
            }
            Placeholder placeholder = new Placeholder(path, format);
            if (format != null && !ValueFormats.isFormat(format)) {
                problems.add("line " + number + ": " + placeholder + ": " + ValueFormats.notAFormat(format));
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

        /** Creates an open block. */
        OpenBlock(Kind kind, String path, int number) {
            this.kind = kind;
            this.path = path;
            this.number = number;
        }

        /** Returns the open marker as written in the template. */
        String marker() {
            return "{{#" + kind.word() + " " + path + "}}";
        }
    }
}
