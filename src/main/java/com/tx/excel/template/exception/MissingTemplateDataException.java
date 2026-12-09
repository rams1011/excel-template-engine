package com.tx.excel.template.exception;


import java.util.Collections;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.stream.Collectors;

/**
 * Strict mode: the template uses keys that are not in the data. Nothing is written when this is thrown.
 */
public final class MissingTemplateDataException extends ExcelTemplateException {

    private static final int LISTED = 20;

    private final Map<String, String> missing;

    public MissingTemplateDataException(Map<String, String> missing) {
        super(message(missing));
        this.missing = Collections.unmodifiableMap(new LinkedHashMap<>(missing));
    }

    /** Each missing path, in the order found, with the first template cell that uses it ({@code Sheet1!B5}). */
    public Map<String, String> missing() {
        return missing;
    }

    private static String message(Map<String, String> missing) {
        String listed = missing.entrySet().stream()
                .limit(LISTED)
                .map(entry -> "{{" + entry.getKey() + "}} at " + entry.getValue())
                .collect(Collectors.joining(", "));
        int more = missing.size() - LISTED;
        return "Template uses data that is missing: " + listed + (more > 0 ? " and " + more + " more" : "");
    }
}
