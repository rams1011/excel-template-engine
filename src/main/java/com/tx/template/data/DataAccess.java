package com.tx.template.data;

import com.tx.template.exception.TemplateException;

import java.lang.reflect.Array;
import java.lang.reflect.Field;
import java.lang.reflect.InaccessibleObjectException;
import java.lang.reflect.InvocationTargetException;
import java.lang.reflect.Method;
import java.lang.reflect.Modifier;
import java.lang.reflect.RecordComponent;
import java.sql.Blob;
import java.sql.Clob;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.Collection;
import java.util.HashMap;
import java.util.IdentityHashMap;
import java.util.Iterator;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Optional;
import java.util.function.Function;
import java.util.stream.BaseStream;

/**
 * Reads values from maps, records, JavaBeans and public fields, with keys matched ignoring case. Result sets,
 * streams, iterators and arrays are read once into lists, and {@link Optional} values are unwrapped.
 */
final class DataAccess {

    /** Returned for a key that is not there at all, unlike a key whose value is {@code null}. */
    static final Object MISSING = new Object();

    private static final ClassValue<Map<String, Function<Object, Object>>> PROPERTIES = new ClassValue<>() {
        @Override
        protected Map<String, Function<Object, Object>> computeValue(Class<?> type) {
            return properties(type);
        }
    };

    /** Lists read from one-time sources in this render, so each source is read only once. */
    private final Map<Object, List<?>> read = new IdentityHashMap<>();

    /**
     * Reads a key from a map or a property from an object.
     *
     * @param current a map or an object with properties
     * @param key     the key or property name, matched ignoring case
     * @return the value, or {@link #MISSING} when there is no such key
     */
    static Object child(Object current, String key) {
        if (current instanceof Map<?, ?> map) {
            if (map.containsKey(key)) {
                return map.get(key);
            }
            for (Map.Entry<?, ?> entry : map.entrySet()) {
                if (entry.getKey() != null && key.equalsIgnoreCase(String.valueOf(entry.getKey()))) {
                    return entry.getValue();
                }
            }
            return MISSING;
        }
        Function<Object, Object> property = PROPERTIES.get(current.getClass()).get(key.toLowerCase(Locale.ROOT));
        return property == null ? MISSING : property.apply(current);
    }

    /**
     * Tells whether a value has keys or properties that paths can read.
     *
     * @param value any value
     * @return {@code true} for a map or an object with properties
     */
    static boolean hasProperties(Object value) {
        return value instanceof Map<?, ?> || (value != null && !PROPERTIES.get(value.getClass()).isEmpty());
    }

    /**
     * Tells whether a map or object has a key or property.
     *
     * @param current a map or an object
     * @param key     the key or property name, matched ignoring case
     * @return {@code true} when it has one, even with a {@code null} value
     */
    static boolean has(Object current, String key) {
        if (current instanceof Map<?, ?>) {
            return child(current, key) != MISSING;
        }
        return current != null && PROPERTIES.get(current.getClass()).containsKey(key.toLowerCase(Locale.ROOT));
    }

    /**
     * Converts a value to the form templates use: optionals unwrapped and one-time sources read into lists.
     *
     * @param value any value
     * @return the converted value
     */
    Object normalize(Object value) {
        if (value instanceof Optional<?> optional) {
            value = optional.orElse(null);
        }
        if (value == null || value instanceof Collection<?> || value instanceof Object[] || value instanceof Map<?, ?>) {
            return value;
        }
        if (value instanceof ResultSet || value instanceof BaseStream<?, ?> || value instanceof Iterator<?>
                || value instanceof Iterable<?> || value.getClass().isArray()) {
            Object source = value;
            return read.computeIfAbsent(source, DataAccess::toList);
        }
        return value;
    }

    /** Reads a result set, stream, iterator, iterable or array into a list. */
    private static List<?> toList(Object source) {
        List<Object> list = new ArrayList<>();
        if (source instanceof ResultSet rows) {
            return rows(rows);
        }
        Iterator<?> iterator;
        if (source instanceof BaseStream<?, ?> stream) {
            iterator = stream.iterator();
        } else if (source instanceof Iterator<?> it) {
            iterator = it;
        } else if (source instanceof Iterable<?> iterable) {
            iterator = iterable.iterator();
        } else {
            int length = Array.getLength(source);
            for (int i = 0; i < length; i++) {
                list.add(Array.get(source, i));
            }
            return list;
        }
        iterator.forEachRemaining(list::add);
        return list;
    }

    /**
     * Reads the remaining rows of a result set. The result set is not closed.
     *
     * @param rows the result set, read from its current position
     * @return each row as a map of column label to value
     * @throws TemplateException if the rows cannot be read
     */
    static List<Map<String, Object>> rows(ResultSet rows) {
        try {
            ResultSetMetaData meta = rows.getMetaData();
            int columns = meta.getColumnCount();
            String[] labels = new String[columns];
            for (int c = 0; c < columns; c++) {
                labels[c] = meta.getColumnLabel(c + 1);
            }
            List<Map<String, Object>> list = new ArrayList<>();
            while (rows.next()) {
                Map<String, Object> row = new LinkedHashMap<>();
                for (int c = 0; c < columns; c++) {
                    // With two columns of the same label (a join without aliases) the first one wins.
                    row.putIfAbsent(labels[c], column(rows.getObject(c + 1)));
                }
                list.add(row);
            }
            return list;
        } catch (SQLException exception) {
            throw new TemplateException("Failed to read the rows of a ResultSet: " + exception.getMessage(), exception);
        }
    }

    /** Converts a column value to one a cell can show: large text read, binary data dropped, SQL arrays as lists. */
    private static Object column(Object value) throws SQLException {
        if (value instanceof Clob clob) {
            long length = clob.length();
            return clob.getSubString(1, (int) Math.min(length, Integer.MAX_VALUE));
        }
        if (value instanceof Blob || value instanceof byte[]) {
            return null;
        }
        if (value instanceof java.sql.Array array) {
            return toList(array.getArray());
        }
        return value;
    }

    /** Finds a class's readable properties by lower-case name; JDK classes have none. */
    private static Map<String, Function<Object, Object>> properties(Class<?> type) {
        String name = type.getName();
        if (type.isPrimitive() || type.isArray() || name.startsWith("java.") || name.startsWith("javax.")
                || name.startsWith("jdk.") || name.startsWith("sun.")) {
            return Map.of();
        }
        Map<String, Function<Object, Object>> found = new HashMap<>();
        if (type.isRecord()) {
            for (RecordComponent component : type.getRecordComponents()) {
                add(found, component.getName(), component.getAccessor());
            }
            return found;
        }
        for (Method method : type.getMethods()) {
            if (Modifier.isStatic(method.getModifiers()) || method.getParameterCount() != 0
                    || method.getDeclaringClass() == Object.class) {
                continue;
            }
            String property = property(method);
            if (property != null) {
                add(found, property, method);
            }
        }
        // A getter wins over a public field of the same name.
        for (Field field : type.getFields()) {
            if (!Modifier.isStatic(field.getModifiers()) && open(field)) {
                found.putIfAbsent(field.getName().toLowerCase(Locale.ROOT), target -> {
                    try {
                        return field.get(target);
                    } catch (IllegalAccessException exception) {
                        throw new TemplateException("Cannot read field " + field, exception);
                    }
                });
            }
        }
        return found;
    }

    /** Returns the property a getter reads, such as {@code Name} for {@code getName}, or {@code null}. */
    private static String property(Method method) {
        String name = method.getName();
        if (name.startsWith("get") && name.length() > 3 && method.getReturnType() != void.class) {
            return name.substring(3);
        }
        if (name.startsWith("is") && name.length() > 2
                && (method.getReturnType() == boolean.class || method.getReturnType() == Boolean.class)) {
            return name.substring(2);
        }
        return null;
    }

    /** Adds a property read by a method, unless reflection cannot reach the method. */
    private static void add(Map<String, Function<Object, Object>> found, String property, Method method) {
        if (!open(method)) {
            return;
        }
        found.putIfAbsent(property.toLowerCase(Locale.ROOT), target -> {
            try {
                return method.invoke(target);
            } catch (InvocationTargetException exception) {
                Throwable cause = exception.getCause();
                throw new TemplateException("Reading " + property + " from " + target.getClass().getName()
                        + " failed: " + cause, cause);
            } catch (IllegalAccessException exception) {
                throw new TemplateException("Cannot read " + property + " from " + target.getClass().getName(),
                        exception);
            }
        });
    }

    /** Lets reflection reach a public member of a class that is not public, such as a nested record. */
    private static boolean open(java.lang.reflect.AccessibleObject member) {
        try {
            member.setAccessible(true);
            return true;
        } catch (InaccessibleObjectException | SecurityException closed) {
            return false;
        }
    }
}
