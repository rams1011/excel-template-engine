package com.tx.template.exception;


import java.util.Collections;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.stream.Collectors;

/**
 * Thrown in strict mode when the template uses keys that are not in the data. Nothing is written when it is thrown.
 */
public final class MissingTemplateDataException extends TemplateException {

    private static final int LISTED = 20;

    private final Map<String, String> missing;

    /**
     * Creates an exception listing the missing keys.
     *
     * @param missing each missing path with the first template cell that uses it
     */
    public MissingTemplateDataException(Map<String, String> missing) {
        super(message(missing));
        this.missing = Collections.unmodifiableMap(new LinkedHashMap<>(missing));
    }

    /**
     * Returns the missing paths in the order they were found.
     *
     * @return each missing path with the first template cell that uses it, such as {@code Sheet1!B5}
     */
    public Map<String, String> missing() {
        return missing;
    }

    /** Builds the message from the first {@value #LISTED} missing paths. */
    private static String message(Map<String, String> missing) {
        String listed = missing.entrySet().stream()
                .limit(LISTED)
                .map(entry -> "{{" + entry.getKey() + "}} at " + entry.getValue())
                .collect(Collectors.joining(", "));
        int more = missing.size() - LISTED;
        return "Template uses data that is missing: " + listed + (more > 0 ? " and " + more + " more" : "");
    }
}
