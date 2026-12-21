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
 * The data a template is filled from, with one nested scope per list item. Paths use dots, such as
 * {@code totals.COMPANIES}, and match keys ignoring case.
 *
 * <p>Inside a list item, {@code @root.} reads from the root data, the list's own path reads from the item, and
 * other names try the item's fields first, then the enclosing scopes out to the root.</p>
 */
public final class TemplateData {

    /** Path prefix that always reads from the root data. */
    public static final String ROOT = "@root";

    /** Returned for a key that is not in the data at all, unlike a key whose value is {@code null}. */
    private static final Object MISSING = DataAccess.MISSING;

    /** The item of the blank row kept for an empty list: every field is blank, none is missing. */
    private static final Object EMPTY_ROW = new Object();

    /** The root object; root scope only. */
    private final Object values;
    /** Reads objects and one-time lists for this render; root scope only. */
    private final DataAccess access;
    private final TemplateData parent;
    private final TemplateData root;
    /** The list path of an item scope, split into segments. */
    private final String[] listPath;
    private final Object item;
    /** Missing keys found so far, or {@code null} when missing keys are allowed; root scope only. */
    private final MissingKeys missing;
    /** How dates are written in this render; root scope only. */
    private final TemplateDates dates;
    /** The place in the template being filled, for messages; root scope only. */
    private final Place place;

    /**
     * Creates lenient data from a map, with the default date settings.
     *
     * @param values the values by key
     */
    public TemplateData(Map<String, ?> values) {
        this(values, false);
    }

    /**
     * Creates data with the default date settings.
     *
     * @param values a map, a record or a JavaBean
     * @param strict {@code true} to report missing keys through {@link #checkNoneMissing()}
     */
    public TemplateData(Object values, boolean strict) {
        this(values, strict, TemplateDates.defaults());
    }

    /**
     * Creates data.
     *
     * @param values a map, a record or a JavaBean
     * @param strict {@code true} to report missing keys through {@link #checkNoneMissing()}
     * @param dates  time zone and formats for dates; {@code null} for the defaults
     * @throws TemplateException if the values are not a map, a record or a JavaBean
     */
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
        this.place = new Place();
    }

    /** Creates the scope of one list item. */
    private TemplateData(TemplateData parent, String listPath, Object item) {
        this.values = null;
        this.access = null;
        this.dates = null;
        this.parent = parent;
        this.root = parent.root;
        this.listPath = listPath.split("\\.");
        this.item = item;
        this.missing = null;
        this.place = null;
    }

    /**
     * Reads the value at a path. In strict mode a missing key is recorded with the position last given to
     * {@code at}.
     *
     * @param path dotted path, such as {@code totals.COMPANIES}
     * @return the value, or {@code null} when it or any part of the path is missing or {@code null}
     */
    public Object get(String path) {
        if (path == null || path.isBlank()) {
            return null;
        }
        Object value = resolve(path.split("\\."));
        if (value == MISSING) {
            if (root.missing != null) {
                root.missing.add(path, where());
            }
            return null;
        }
        return value;
    }

    /** Returns how date and time values are written in this render. */
    public TemplateDates dates() {
        return root.dates;
    }

    /**
     * Records the sheet being filled, for messages.
     *
     * @param sheetName the sheet's name
     */
    public void onSheet(String sheetName) {
        root.place.sheet = sheetName;
    }

    /**
     * Records the template cell being filled, for messages.
     *
     * @param row    zero-based row, or -1 for a header or footer
     * @param column zero-based column
     */
    public void at(int row, int column) {
        root.place.row = row;
        root.place.column = column;
        root.place.position = null;
    }

    /**
     * Records the place in a text template being filled, for messages.
     *
     * @param position the place, such as {@code line 4}
     */
    public void at(String position) {
        root.place.position = position;
    }

    /**
     * Describes the place last given to {@code onSheet} and {@code at}.
     *
     * @return the place, such as {@code Data!B5}, {@code Data header/footer} or {@code line 4}
     */
    public String where() {
        return root.place.describe();
    }

    /**
     * Fails in strict mode when any path read so far was missing. Does nothing otherwise.
     *
     * @throws MissingTemplateDataException if keys were missing in strict mode
     */
    public void checkNoneMissing() {
        if (root.missing != null && !root.missing.found.isEmpty()) {
            throw new MissingTemplateDataException(root.missing.found);
        }
    }

    /** Reads a path in this scope, falling back to the enclosing scopes; returns {@link #MISSING} if absent. */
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

    /**
     * Creates the scope of the blank row kept for an empty list, where the list's fields are blank.
     *
     * @param listPath path of the list
     * @return the scope
     */
    public TemplateData forEmptyTable(String listPath) {
        return new TemplateData(this, listPath, EMPTY_ROW);
    }

    /** The missing keys of one render, in the order found, each with the first template position using it. */
    private static final class MissingKeys {
        private final Map<String, String> found = new LinkedHashMap<>();

        /** Records a missing path at a place, unless it was recorded before. */
        void add(String path, String where) {
            found.putIfAbsent(path, where);
        }
    }

    /** The place in the template being filled: a sheet's cell or header and footer, or a place in a text template. */
    private static final class Place {
        private String sheet;
        private int row = -1;
        private int column = -1;
        /** A place in a text template; when set, it is used instead of the sheet and cell. */
        private String position;

        /** Describes the place. */
        String describe() {
            if (position != null) {
                return position;
            }
            String where = sheet == null ? "?" : sheet;
            return row < 0 ? where + " header/footer" : where + "!" + CellReference.convertNumToColString(column) + (row + 1);
        }
    }

    /**
     * Finds the list a path reads a field of: the shortest leading part of the path that names a list.
     *
     * @param path dotted path, such as {@code dwp.COMPANY_CD}
     * @return the list's path, such as {@code dwp}, spelled as in the path; or {@code null} when there is none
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

    /**
     * Reads the list at a path.
     *
     * @param path dotted path of the list
     * @return the list's items, or an empty list when the value is not a list
     */
    public List<?> listAt(String path) {
        return asList(get(path));
    }

    /**
     * Tells whether the value at a path counts as true for {@code #if}.
     *
     * @param path dotted path of the value
     * @return {@code true} when the value is true; see {@link #isTruthyValue}
     */
    public boolean isTruthy(String path) {
        return isTruthyValue(get(path));
    }

    /**
     * Tells whether a value counts as true for {@code #if}.
     *
     * @param value any value
     * @return {@code false} for {@code null}, {@code false}, zero, an empty list, empty text, "false" and "0"
     */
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
     * Creates the scope of one list item. Paths not found on the item are read from this scope.
     *
     * @param listPath path of the list
     * @param item     the item
     * @return the scope
     */
    public TemplateData forTableRow(String listPath, Object item) {
        return new TemplateData(this, listPath, item);
    }

    /** Follows path segments from an object; returns {@link #MISSING} when a key is not there. */
    private Object walk(Object current, String[] segments, int from) {
        DataAccess reader = root.access;
        current = reader.normalize(current);
        for (int i = from; i < segments.length; i++) {
            if (current == null) {
                // A null on the way makes the whole value blank, not missing.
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

    /** Tells whether a path starts with a prefix, ignoring case. */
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

    /**
     * Tells whether a value is a list, once streams, result sets and the like have been read.
     *
     * @param value any value
     * @return {@code true} for a collection or an object array
     */
    public static boolean isList(Object value) {
        return value instanceof Collection<?> || value instanceof Object[];
    }

    /** Returns a list's items as a {@link List}, or an empty list for other values. */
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
