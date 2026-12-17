package com.tx.template.exception;

/**
 * Thrown when a template cannot be rendered: the template is invalid, the data does not fit it, or a file
 * cannot be read or written.
 */
public class TemplateException extends RuntimeException {

    /**
     * Creates an exception with a message.
     *
     * @param message what went wrong
     */
    public TemplateException(String message) {
        super(message);
    }

    /**
     * Creates an exception with a message and the failure that caused it.
     *
     * @param message what went wrong
     * @param cause   the underlying failure
     */
    public TemplateException(String message, Throwable cause) {
        super(message, cause);
    }
}
