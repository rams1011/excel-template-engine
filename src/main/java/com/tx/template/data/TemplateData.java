package com.tx.template.data;

import com.tx.template.exception.TemplateException;
import com.tx.template.exception.MissingTemplateDataException;
import org.apache.poi.ss.util.CellReference;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collection;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * Read-only view of the data a template is filled from: the root object passed to
 * {@link com.tx.template.excel.ExcelTemplateEngine} or {@link com.tx.template.csv.CsvTemplateEngine} (a {@link Map},
 * a record or a JavaBean), and inside
 * lists one nested scope per item. See {@link DataAccess} for the kinds of objects and lists understood.
 *
 * <p>Paths use dots ({@code totals.COMPANIES}) and match map keys and property names case-insensitively. Inside a list item
 * (a {@code #each} iteration or a one-row table row) a path is resolved in this order:</p>
 * <ol>
 *   <li>{@code @root.…} always reads from the root data;</li>
 *   <li>the list's own path reads from the current item: in {@code {{#each dwp.surcharge}}} both
 *   {@code {{dwp.surcharge.SURCHARGE_AMT}}} and {@code {{SURCHARGE_AMT}}} give the surcharge's amount, and {@code {{dwp.surcharge}}}
 *   is the item itself (useful for lists of plain values);</li>
 *   <li>other names try the item's fields first, then the enclosing scopes out to the root. An item
 *   field therefore hides a root field of the same name; reach the root one with {@code @root.}.</li>
 * </ol>
 */
public final class TemplateData {

    /** Prefix that always resolves from the root data. */
    public static final String ROOT = "@root";

    /** What a lookup gives for a key that is not in the data at all (unlike a key whose value is null). */
    private static final Object MISSING = DataAccess.MISSING;

    /** The item of the one row an empty one-row table keeps: every field of it is blank, none missing. */
    private static final Object EMPTY_ROW = new Object();

    /** Root only: the root object. */
    private final Object values;
    /** Root only: reads objects and one-shot lists for this render. */
    private final DataAccess access;
    private final TemplateData parent;
    private final TemplateData root;
    /** The list path of an item scope, split into segments once. */
    private final String[] listPath;
    private final Object item;
    /** Root only: missing keys found so far, or {@code null} when missing keys are allowed. */
    private final MissingKeys missing;
    /** Root only: how dates are written in this render. */
    private final TemplateDates dates;

    public TemplateData(Map<String, ?> values) {
        this(values, false);
    }

    /**
     * @param strict whether a placeholder or marker naming a key that is not in the data is an error;
     *               the keys found are reported by {@link #checkNoneMissing()}
     */
    public TemplateData(Object values, boolean strict) {
        this(values, strict, TemplateDates.defaults());
    }

    /** @param dates how date and time values are written (time zone, formats) */
    public TemplateData(Object values, boolean strict, TemplateDates dates) {
        this.dates = dates == null ? TemplateDates.defaults() : dates;
        this.access = new DataAccess();
        if (values instanceof Map<?, ?> map) {
            this.values = new LinkedHashMap<>(map);
        } else {
            Object root = access.normalize(values);
            if (root != null && !DataAccess.hasProperties(root)) {
                throw new TemplateException("Template data must be a Map, a record or a JavaBean with getters, not "
                        + root.getClass().getName());
            }
            this.values = root == null ? Map.of() : root;
        }
        this.parent = null;
        this.root = this;
        this.listPath = new String[0];
        this.item = null;
        this.missing = strict ? new MissingKeys() : null;
    }

    private TemplateData(TemplateData parent, String listPath, Object item) {
        this.values = null;
        this.access = null;
        this.dates = null;
        this.parent = parent;
        this.root = parent.root;
        this.listPath = listPath.split("\\.");
        this.item = item;
        this.missing = null;
    }

    /**
     * Resolves {@code path}; {@code null} if any segment is missing or null. In strict mode a missing key
     * is recorded against the template position last given to {@link #at}.
     */
    public Object get(String path) {
        if (path == null || path.isBlank()) {
            return null;
        }
        Object value = resolve(path.split("\\."));
        if (value == MISSING) {
            if (root.missing != null) {
                root.missing.add(path);
            }
            return null;
        }
        return value;
    }

    /** How date and time values are written in this render. */
    public TemplateDates dates() {
        return root.dates;
    }

    /** Names the sheet being filled, for strict-mode reports. */
    public void onSheet(String sheetName) {
        if (root.missing != null) {
            root.missing.sheet = sheetName;
        }
    }

    /** Names the template cell whose placeholders are being filled ({@code row} {@code -1}: header/footer). */
    public void at(int row, int column) {
        if (root.missing != null) {
            root.missing.row = row;
            root.missing.column = column;
            root.missing.position = null;
        }
    }

    /** Names the place in a text template being filled, such as {@code line 4}, for strict-mode reports. */
    public void at(String position) {
        if (root.missing != null) {
            root.missing.position = position;
        }
    }

    /**
     * Strict mode: throws if any lookup so far named a key that is not in the data. Does nothing
     * otherwise.
     */
    public void checkNoneMissing() {
        if (root.missing != null && !root.missing.found.isEmpty()) {
            throw new MissingTemplateDataException(root.missing.found);
        }
    }

    private Object resolve(String[] segments) {
        if (parent == null) {
            int from = ROOT.equals(segments[0]) ? 1 : 0;
            return walk(values, segments, from);
        }
        if (startsWith(segments, listPath)) {
            return item == EMPTY_ROW ? null : walk(item, segments, listPath.length);
        }
        if (ROOT.equals(segments[0])) {
            return root.resolve(segments);
        }
        if (item != EMPTY_ROW && DataAccess.has(item, segments[0])) {
            return walk(item, segments, 0);
        }
        Object outer = parent.resolve(segments);
        return outer == MISSING && item == EMPTY_ROW ? null : outer;
    }

    /** Scope for the one row an empty one-row table keeps: the list's fields are blank there. */
    public TemplateData forEmptyTable(String listPath) {
        return new TemplateData(this, listPath, EMPTY_ROW);
    }

    /** Missing keys of one render, in the order found, each with the first template position using it. */
    private static final class MissingKeys {
        private final Map<String, String> found = new LinkedHashMap<>();
        private String sheet;
        private int row = -1;
        private int column = -1;
        /** A text template's place; when set, it is used instead of the sheet and cell. */
        private String position;

        void add(String path) {
            if (found.containsKey(path)) {
                return;
            }
            if (position != null) {
                found.put(path, position);
                return;
            }
            String where = sheet == null ? "?" : sheet;
            if (row < 0) {
                where += " header/footer";
            } else {
                where += "!" + CellReference.convertNumToColString(column) + (row + 1);
            }
            found.put(path, where);
        }
    }

    /**
     * The list a placeholder path iterates when it is used in a one-row table: the shortest leading part
     * of {@code path} that names a list and is followed by a field ({@code dwp.COMPANY_CD} gives
     * {@code dwp}, {@code dwp.surcharge.SURCHARGE_AMT} gives {@code dwp.surcharge}), spelled as in {@code path};
     * otherwise {@code null}.
     */
    public String tableKey(String path) {
        if (path == null || path.isBlank()) {
            return null;
        }
        String[] segments = path.split("\\.");
        int from = ROOT.equals(segments[0]) ? 1 : 0;
        for (int end = from + 1; end < segments.length; end++) {
            String[] prefix = Arrays.copyOf(segments, end);
            if (isList(resolve(prefix))) {
                return String.join(".", prefix);
            }
        }
        return null;
    }

    public List<?> listAt(String path) {
        return asList(get(path));
    }

    public boolean isTruthy(String path) {
        return isTruthyValue(get(path));
    }

    /** Rules for {@code {{#if path}}}: non-null, non-empty collections, and common false string/number forms. */
    public static boolean isTruthyValue(Object value) {
        if (value == null) {
            return false;
        }
        if (value instanceof Boolean flag) {
            return flag;
        }
        if (value instanceof Number number) {
            return number.doubleValue() != 0;
        }
        if (isList(value)) {
            return !asList(value).isEmpty();
        }
        String text = String.valueOf(value).trim();
        if (text.isEmpty() || "false".equalsIgnoreCase(text) || "0".equals(text)) {
            return false;
        }
        return true;
    }

    /**
     * Scope for one item of the list at {@code listPath} (a {@code #each} iteration or one-row table row).
     * Nothing is copied: lookups fall back to this scope's parents.
     */
    public TemplateData forTableRow(String listPath, Object item) {
        return new TemplateData(this, listPath, item);
    }

    private Object walk(Object current, String[] segments, int from) {
        DataAccess reader = root.access;
        current = reader.normalize(current);
        for (int i = from; i < segments.length; i++) {
            if (current == null) {
                // A null on the way (a missing parent row, say) makes the whole value blank, not missing.
                return null;
            }
            current = DataAccess.child(current, segments[i]);
            if (current == MISSING) {
                return MISSING;
            }
            current = reader.normalize(current);
        }
        return current;
    }

    private static boolean startsWith(String[] segments, String[] prefix) {
        if (segments.length < prefix.length) {
            return false;
        }
        for (int i = 0; i < prefix.length; i++) {
            if (!segments[i].equalsIgnoreCase(prefix[i])) {
                return false;
            }
        }
        return true;
    }

    /** A list as templates see it, once {@link DataAccess} has read streams, result sets and the like. */
    public static boolean isList(Object value) {
        return value instanceof Collection<?> || value instanceof Object[];
    }

    private static List<?> asList(Object value) {
        if (value instanceof List<?> list) {
            return list;
        }
        if (value instanceof Collection<?> collection) {
            return new ArrayList<>(collection);
        }
        if (value instanceof Object[] array) {
            return Arrays.asList(array);
        }
        return List.of();
    }
}
